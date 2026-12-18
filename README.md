# VA LiDAR Downloader for MicroStation 2026

Created by Robert Ratliff.

**Website:** https://robertratliff-bentley.github.io/VA_LiDAR_Downloader/

This tool downloads USGS 3DEP and VGIN LiDAR point clouds and DEMs for a fenced area in MicroStation 2026. It makes VDOT-style major and minor contours on the GIS_USGS_MAJOR_INDEX, GIS_USGS_MAJOR_INDEX_TEXT, GIS_USGS_MINOR_INDEX and GIS_USGS_MINOR_INDEX_TEXT levels (level, color, line style and weight are editable on the DEM & Contours tab), draws a red LiDAR tile index, and attaches the results to the active DGN.

## Screenshots

| Light mode | Dark mode |
|---|---|
| ![Search tab, light](docs/assets/screens/light-search.png) | ![DEM and Contours tab, dark](docs/assets/screens/dark-dem-contours.png) |

## Demo

https://github.com/user-attachments/assets/d059ad91-0db9-476a-bd0b-2e88612db259

Two versions are included:

| Version | File | Requires |
|---|---|---|
| Python | `installer/macro/VA_LiDAR_Downloader.py` | MicroStation Python plus the libraries below |
| VBA | `installer/macro/VA_LiDAR_Downloader.mvba` | Nothing extra |

## Install

1. Download **VA_LiDAR_Installer_v2.1.0.zip** from [Releases](../../releases) and unzip it. You can also clone this repo and use the `installer` folder.
2. Close MicroStation.
3. Double-click `Install_VA_LiDAR.bat` and approve the Administrator prompt.
4. Pick the WorkSet Macros folder. Both macros are copied there.

The installer adds these libraries to MicroStation's Python (`C:\ProgramData\Bentley\PowerPlatformPython`), installing offline from the bundled `installer/wheels` folder:
- Required: numpy 1.26, pyproj, laspy, lazrs, matplotlib, contourpy, Pillow
- Optional: rasterio, scipy

See `installer/README.txt` for options.

## Run

- **Python:** open the Python Manager and run `VA_LiDAR_Downloader.py`.
- **VBA:** use the key-in `vba run [VA_LiDAR_Downloader]modMain.Main`.

## Job Aid

A 16-page, step-by-step VDOT Job Aid with screenshots:

- [Job Aid (PDF)](docs/jobaid/VA_LiDAR_Downloader_Job_Aid.pdf)
- [Job Aid (PowerPoint)](docs/jobaid/VA_LiDAR_Downloader_Job_Aid.pptx)

[![Job Aid cover](docs/jobaid/job_aid_cover.png)](docs/jobaid/VA_LiDAR_Downloader_Job_Aid.pdf)

## Repository layout

```
installer/          Offline installer (Install_VA_LiDAR.bat, Install.ps1, wheels, macros)
  macro/            VA_LiDAR_Downloader.py and VA_LiDAR_Downloader.mvba
  wheels/           Python 3.12 win_amd64 wheels for offline install
vba/                VBA source (src/*.bas, form code) and Build_MVBA.ps1 to rebuild the .mvba
```
