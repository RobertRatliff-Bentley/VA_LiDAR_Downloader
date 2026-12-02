param([ValidateSet('build', 'run', 'status', 'unload', 'deploy')][string]$Action = 'build',
      [string]$Macro = '', [int]$Wait = 60, [string]$Done = '', [switch]$WithTests, [switch]$NoSave)
# Builds VA_LiDAR_Downloader.mvba inside the running MicroStation through the VBA editor object model.
#   build : fresh project from a template shell, form via modBuild, import modules, compile, save
#   run   : vba run [VA_LiDAR_Downloader]<Macro>, logging any VBA error dialogs
#   deploy: copy the built .mvba to the WorkSet Macros folder
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$src = "$root\src"
$buildDir = "$root\build"
$mvba = "$buildDir\VA_LiDAR_Downloader.mvba"
$projName = 'VA_LiDAR_Downloader'
$macros = 'C:\ProgramData\Bentley\MicroStation 2026\Configuration\WorkSpaces\Test\WorkSets\Test\Standards\Macros'
$template = "$macros\VDOT_LRS_Linear_Milepost.mvba"
$watchLog = "$env:TEMP\vba_lidar_watch.log"
$app = [Runtime.InteropServices.Marshal]::GetActiveObject('MicroStationDGN.Application')

function Get-Proj { foreach ($p in $app.VBE.VBProjects) { if ($p.FileName -ieq $mvba) { return $p } }; return $null }
function Start-Watch([int]$seconds, [switch]$dbg) {
    Remove-Item $watchLog -ErrorAction SilentlyContinue
    $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$root\vba_watch.ps1`"", '-Seconds', $seconds, '-Log', "`"$watchLog`"")
    if ($dbg) { $a += '-DebugErrors' }
    Start-Process powershell -WindowStyle Hidden -ArgumentList $a | Out-Null
    Start-Sleep -Milliseconds 1500
}
function Show-Watch { if (Test-Path $watchLog) { Get-Content $watchLog } }
function Import-Text($proj, [string]$file) {
    $text = ([IO.File]::ReadAllText($file) -replace "`r`n", "`n") -replace "`n", "`r`n"
    $tmp = Join-Path $env:TEMP (Split-Path $file -Leaf)
    [IO.File]::WriteAllText($tmp, $text, [Text.Encoding]::ASCII)
    [void]$proj.VBComponents.Import($tmp)
}
function Send-Wait([string]$keyin, [scriptblock]$until, [int]$seconds = 10) {
    $app.CadInputQueue.SendKeyin($keyin)
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.Elapsed.TotalSeconds -lt $seconds) { Start-Sleep -Milliseconds 300; if (& $until) { return $true } }
    return $false
}

if ($Action -eq 'status') {
    foreach ($p in $app.VBE.VBProjects) { "{0} | {1} | saved={2}" -f $p.Name, $p.FileName, $p.Saved }
    exit
}
if ($Action -eq 'unload') { [void](Send-Wait "vba unload $mvba" { -not (Get-Proj) }); "loaded: " + [bool](Get-Proj); exit }
if ($Action -eq 'deploy') { Copy-Item $mvba "$macros\VA_LiDAR_Downloader.mvba" -Force; "deployed to $macros"; exit }

if ($Action -eq 'build') {
    New-Item -ItemType Directory -Force $buildDir | Out-Null
    if (Get-Proj) { if (-not (Send-Wait "vba unload $mvba" { -not (Get-Proj) })) { throw 'Could not unload the previous build' } }
    Copy-Item $template $mvba -Force
    if (-not (Send-Wait "vba load $mvba" { Get-Proj })) { throw "Could not load $mvba" }
    $proj = Get-Proj
    foreach ($c in @($proj.VBComponents)) { if ($c.Type -in 1, 2, 3) { $proj.VBComponents.Remove($c) } }
    $proj.Name = $projName
    $proj.Description = 'Virginia LiDAR & DEM Downloader (VBA) - Created By: Robert Ratliff'
    foreach ($r in @($proj.References)) { if (-not $r.BuiltIn -and -not $r.IsBroken -and $r.Name -notin 'stdole', 'MSForms', 'MicroStationDGN') { "reference kept: $($r.Name)" } }

    # 1. form (modBuild is self-contained so it can run before the other modules exist)
    $reg = 'HKCU:\Software\VB and VBA Program Settings\VA_LiDAR_Downloader_VBA\Build'
    New-Item -Force $reg | Out-Null
    Set-ItemProperty $reg -Name Src -Value $root
    Import-Text $proj "$src\modBuild.bas"
    Start-Watch 30
    $app.CadInputQueue.SendKeyin("vba run [$projName]modBuild.BuildForm")
    $ok = $false
    for ($i = 0; $i -lt 40; $i++) {
        Start-Sleep -Milliseconds 500
        foreach ($c in $proj.VBComponents) { if ($c.Name -eq 'frmLidar' -and $c.CodeModule.CountOfLines -gt 100) { $ok = $true } }
        if ($ok) { break }
    }
    $w = Show-Watch; if ($w) { "DIALOGS:"; $w }
    if (-not $ok) { throw 'modBuild.BuildForm did not create frmLidar' }
    $form = $proj.VBComponents.Item('frmLidar')
    "form built: $($form.Designer.Controls.Count) controls"
    $proj.VBComponents.Remove($proj.VBComponents.Item('modBuild'))

    # 2. modules
    foreach ($n in 'modMain', 'modJson', 'modNet', 'modDecode', 'modGeo', 'modTiff', 'modDem', 'modContour', 'modSearch', 'modDgn', 'modLaz') { Import-Text $proj "$src\$n.bas" }
    Import-Text $proj "$src\clsFencePicker.cls"
    if ($WithTests) { Import-Text $proj "$src\modTests.bas" }
    "imported modules"

    # 3. compile
    $app.VBE.ActiveVBProject = $proj
    $btn = $app.VBE.CommandBars.FindControl(1, 578)
    if ($btn.Enabled) {
        Start-Watch 25
        $btn.Execute()
        Start-Sleep -Milliseconds 1000
        $errors = Show-Watch
        if ($errors) {
            "COMPILE ERROR:"; $errors
            try {
                $pane = $app.VBE.ActiveCodePane
                $sl = 0; $sc = 0; $el = 0; $ec = 0
                $pane.GetSelection([ref]$sl, [ref]$sc, [ref]$el, [ref]$ec)
                $cm = $pane.CodeModule
                "  in $($cm.Parent.Name) line $sl col $sc-$ec"
                ($cm.Lines([Math]::Max(1, $sl - 2), 5) -split "`r`n") | ForEach-Object { "    | $_" }
            } catch { "  (could not read selection: $($_.Exception.Message))" }
            try { $app.VBE.MainWindow.Visible = $false } catch {}
            exit 2
        }
    }
    "compiled OK"
    try { $app.VBE.MainWindow.Visible = $false } catch {}
    if (-not $NoSave -and -not $WithTests) {
        $before = (Get-Item $mvba).LastWriteTime
        $app.VBE.ActiveVBProject = $proj
        $app.VBE.CommandBars.FindControl(1, 3).Execute()
        $tries = 0
        while ($tries -lt 20 -and ((Get-Item $mvba).LastWriteTime -le $before -or -not $proj.Saved)) { Start-Sleep -Milliseconds 500; $tries++ }
        if ((Get-Item $mvba).LastWriteTime -le $before) { throw 'The project was not saved.' }
        "saved $mvba ($((Get-Item $mvba).Length) bytes)"
        foreach ($c in $proj.VBComponents) { if ($c.Type -eq 3) { $c.Export("$buildDir\$($c.Name).frm") } }
    }
    exit 0
}

if ($Action -eq 'run') {
    if ($Done) { Remove-Item $Done -ErrorAction SilentlyContinue }
    Start-Watch ($Wait + 5) -dbg
    $app.CadInputQueue.SendKeyin("vba run [$projName]$Macro")
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.Elapsed.TotalSeconds -lt $Wait) {
        Start-Sleep -Milliseconds 500
        if ($Done -and (Test-Path $Done)) { break }
        if (-not $Done -and $sw.Elapsed.TotalSeconds -gt 3) { break }
    }
    "elapsed {0:n1}s; done-file: {1}" -f $sw.Elapsed.TotalSeconds, $(if ($Done) { Test-Path $Done } else { 'n/a' })
    $w = Show-Watch
    if ($w) {
        "DIALOGS:"; $w
        Start-Sleep 1
        try {
            $pane = $app.VBE.ActiveCodePane; $sl = 0; $sc = 0; $el = 0; $ec = 0
            $pane.GetSelection([ref]$sl, [ref]$sc, [ref]$el, [ref]$ec); $cm = $pane.CodeModule
            "  at $($cm.Parent.Name) line $sl"
            ($cm.Lines([Math]::Max(1, $sl - 3), 6) -split "`r`n") | ForEach-Object { "    | $_" }
        } catch { "  (no selection)" }
        try { $app.VBE.CommandBars.FindControl(1, 228).Execute() } catch {}
        try { $app.VBE.MainWindow.Visible = $false } catch {}
    }
}
