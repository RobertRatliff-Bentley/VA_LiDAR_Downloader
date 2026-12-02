# VA LiDAR & DEM Downloader – VBA edition (v2.0.0)

A pure MicroStation VBA port of `VA_LiDAR_Downloader.py`. It needs no Python or other external tools.

## Install / run
1. Copy `build\VA_LiDAR_Downloader.mvba` into a folder on `MS_VBASEARCHDIRECTORIES`, for example
   `...\WorkSets\Test\Standards\Macros\`. `Build_MVBA.ps1 -Action deploy` does this for you.
2. Run this key-in in MicroStation:
   `vba run [VA_LiDAR_Downloader]modMain.Main`
   (If the project isn't loaded yet, run `vba load VA_LiDAR_Downloader` first.)

## Features
- Search USGS 3DEP (TNM) and VGIN for DEM or LPC tiles that overlap the fence or model extents.
- Place Fence: the window hides while you place the fence and comes back afterward. The fence status is shown in the window.
- Downloads resume partial files and reuse tiles already on disk. Settings and the folder are remembered.
- The DEM is mosaicked, cropped and reprojected to VA State Plane (EPSG 2283/2284, ftUS) as a float32 GeoTIFF.
- VDOT contours (preset or Auto-Detect intervals), with separate major and minor colors.
- Labels are placed along the major contours, with masks and line breaks under them.
- Remove previous contours before rerunning. Draw a red LiDAR tile index with tile labels.
- Rasters and point clouds are attached to the DGN, with optional clip to the fence.
  Point clouds are clipped through a temporary fence shape (Clip Point Cloud > Element, with "Apply to all" on).
- "Ground points only (Class 2)" (on by default) filters each LAS/LAZ with MicroStation's bundled
  `laszip3.dll` into `<tile>_ground.laz`. That file is attached instead of the original and reused on later runs.
  The filter takes about 2 minutes per 30-million-point tile.
- Light/Dark mode toggle, VDOT logo, tooltips on every control, and a VGIN web app button.

## Limitations vs. the Python version
- Point clouds are not cropped, merged, reprojected, or used for contours. Only the ground filter above is applied.
  LAS/LAZ files are attached through MicroStation's POD Convert dialog.
  When only point cloud tiles are downloaded and Contours is on, the app automatically downloads the
  matching bare-earth USGS 1 m DEM (VGIN as a fallback) and makes the contours from it.
- MSForms styling is approximate compared with the PyQt UI.

## Rebuild from source
Run from PowerShell, with MicroStation open:
```
powershell -NoProfile -ExecutionPolicy Bypass -File .\Build_MVBA.ps1 -Action build     # compile + save build\*.mvba
powershell -NoProfile -ExecutionPolicy Bypass -File .\Build_MVBA.ps1 -Action deploy    # copy to Standards\Macros
```
`-WithTests` adds `src\modTests.bas` (unsaved build) for the self-tests: TestBasics, TestSearch, TestTiff, TestDem, TestDgn.

Log file: `%TEMP%\VA_LiDAR_VBA.log`

## Troubleshooting
- **HTTP 429 Too Many Requests**: the USGS server (rockyweb) is rate-limiting. The tool retries each 8 MB chunk up to 15 times with backoff (5-120 s, about 20 min, or the server's Retry-After). If it still fails, wait a few minutes and rerun; partial `.part` files resume where they stopped.


