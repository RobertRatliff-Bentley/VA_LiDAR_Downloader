VA LiDAR Downloader - Installation Package
Created by Robert Ratliff
==========================================

WHAT IT DOES
  1. Installs the Python libraries the tool needs into MicroStation 2026's Python
     (C:\ProgramData\Bentley\PowerPlatformPython\python):
        Required : numpy (kept at 1.x), pyproj, laspy, lazrs, matplotlib, contourpy, Pillow
        Optional : rasterio (fast DEM crop/reproject), scipy (smoother contours)
     PyQt5 is NOT installed - MicroStation ships its own licensed copy.
  2. Verifies every library imports, including LAZ decompression.
  3. Copies the macros into the WorkSet Macros folder you pick
     (existing copies are backed up as .bak):
        VA_LiDAR_Downloader.py    - Python version (uses the libraries above)
        VA_LiDAR_Downloader.mvba  - VBA version (no Python needed)

HOW TO INSTALL
  1. Close MicroStation.
  2. Double-click Install_VA_LiDAR.bat and approve the Administrator prompt.
  3. Choose the Macros folder when asked.
  4. Start MicroStation and run VA_LiDAR_Downloader.py from the Python Manager,
     or the VBA version with the key-in:  vba run [VA_LiDAR_Downloader]modMain.Main

  No internet? The bundled "wheels" folder lets it install offline.
  A log is written to %TEMP%\VA_LiDAR_Install.log.

OPTIONS (install.ps1)
  -MacroFolder "<path>"   Install the macro to a specific folder (no prompt)
  -PythonExe  "<path>"    Use a different python.exe
  -SkipOptional           Skip rasterio and scipy
  -Online                 Ignore bundled wheels and download from PyPI
  -NoPause                Don't wait for Enter at the end (for scripted installs)
  Example: Install_VA_LiDAR.bat -MacroFolder "D:\CAD\Macros" -NoPause

UPDATING THE PACKAGE
  - New macro version: replace macro\VA_LiDAR_Downloader.py or macro\VA_LiDAR_Downloader.mvba.
  - Refresh offline libraries: run Build_Offline_Wheels.bat on a PC with internet.
