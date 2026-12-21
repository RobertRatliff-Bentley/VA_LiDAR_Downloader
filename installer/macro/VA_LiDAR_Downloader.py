# ==============================================================================
# Script Name : VA_LiDAR_Downloader.py
# Description : MicroStation Python (MSPy) tool with PyQt5 GUI to:
#               1. Query VGIN & USGS 3DEP via Active Fence or Model Extents
#               2. Crop, Mosaic & Reproject DEM GeoTIFFs to VA State Plane (ftUS)
#               3. Crop, Merge & Reproject multiple LAZ/LAS Point Clouds into
#                  ONE combined LAZ/POD file using laspy or PDAL
#               4. Generate 3D Major/Minor Contours (VDOT Terrain Guidelines)
#               5. Add Elevation Text Labels along Major Contours in 3D
#               6. Apply Text Masking / Halo & Physically Break Contour Lines
#               7. Auto-attach & Fence-clip outputs in the active DGN
# Author      : Robert Ratliff
# Version     : 2.0.0  (Build 2026-11-03)
# ==============================================================================

from __future__ import annotations  # keeps "np.ndarray" hints safe when numpy is missing

APP_NAME = "Virginia LiDAR & DEM Downloader"
APP_AUTHOR = "Robert Ratliff"
APP_VERSION = "2.0.0"
APP_BUILD_DATE = "2026-11-03"

import os
import re
import sys
import json
import math
import time
import shutil
import zipfile
import threading
import subprocess
import urllib.request
import urllib.parse
import urllib.error
import http.client
import webbrowser

# --- MicroStation API Imports ---
from MSPyBentley import *
from MSPyBentleyGeom import *
from MSPyECObjects import *
from MSPyDgnPlatform import *
from MSPyDgnView import *
from MSPyMstnPlatform import *

# --- PyQt5 GUI Imports ---
from PyQt5.QtWidgets import (
    QApplication, QDialog, QVBoxLayout, QHBoxLayout, QLabel, QComboBox,
    QPushButton, QFileDialog, QTableWidget, QTableWidgetItem, QProgressBar,
    QCheckBox, QLineEdit, QGroupBox, QMessageBox, QHeaderView, QAbstractItemView,
    QDoubleSpinBox, QTabWidget, QWidget, QFrame, QGridLayout, QSizePolicy, QAbstractSpinBox,
    QScrollArea
)
from PyQt5.QtCore import Qt, QThread, QTimer, QSettings, pyqtSignal, QByteArray
from PyQt5.QtGui import QPixmap, QIcon

# --- Optional Geospatial & Scientific Libraries ---
try:
    import numpy as np
    HAS_NUMPY = True
except ImportError:
    HAS_NUMPY = False

try:
    from pyproj import CRS, Transformer
    HAS_PYPROJ = True
except ImportError:
    HAS_PYPROJ = False

try:
    import rasterio
    from rasterio.merge import merge as rio_merge
    from rasterio.warp import (
        calculate_default_transform, reproject, Resampling, transform_bounds as rio_transform_bounds
    )
    from rasterio.transform import from_bounds as rio_from_bounds
    HAS_RASTERIO = True
except ImportError:
    HAS_RASTERIO = False

try:
    from osgeo import gdal, ogr, osr
    gdal.UseExceptions()
    HAS_OSGEO_GDAL = True
except ImportError:
    HAS_OSGEO_GDAL = False

try:
    import laspy
    HAS_LASPY = True
except ImportError:
    HAS_LASPY = False

try:
    # Figure + Agg canvas only: pyplot is not thread-safe and can hijack MicroStation's Qt event loop.
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    HAS_MATPLOTLIB = True
except ImportError:
    HAS_MATPLOTLIB = False

try:
    from scipy.ndimage import gaussian_filter
    HAS_SCIPY = True
except ImportError:
    HAS_SCIPY = False

try:
    import contourpy
    HAS_CONTOURPY = True
except ImportError:
    HAS_CONTOURPY = False

HAS_GDALWARP_CLI = shutil.which("gdalwarp") is not None
HAS_GDAL_CONTOUR_CLI = shutil.which("gdal_contour") is not None
HAS_PDAL_CLI = shutil.which("pdal") is not None

# US Survey Foot conversion factor (exact: 3937 / 1200 = 3.2808333333333333)
METERS_TO_US_SURVEY_FEET = 3937.0 / 1200.0
US_SURVEY_FOOT_IN_METERS = 1200.0 / 3937.0

# Color table slot 255 is the view background color, so filled halos read as a true "wipeout".
HALO_FILL_COLOR = 255

# MicroStation default color-table indices offered for contours (name -> index).
CONTOUR_COLOR_CHOICES = {
    "Red (3)": 3, "Green (2)": 2, "Blue (1)": 1, "Yellow (4)": 4, "Violet (5)": 5,
    "Orange (6)": 6, "Cyan (7)": 7, "White / Black (0)": 0, "Gray (9)": 9, "Brown (36)": 36,
}
CONTOUR_MAJOR_COLOR = 3
CONTOUR_MINOR_COLOR = 2
CONTOUR_MAJOR_WEIGHT = 2
CONTOUR_MINOR_WEIGHT = 0

# Points streamed per laspy chunk (keeps memory bounded for multi-GB tiles).
LAS_CHUNK_POINTS = 2_000_000

DEM_EXTENSIONS = (".tif", ".tiff", ".img")
POINTCLOUD_EXTENSIONS = (".laz", ".las", ".pod")

# ==============================================================================
# VDOT STANDARD TERRAIN-BASED CONTOUR GUIDELINES
# ==============================================================================

VDOT_CONTOUR_PRESETS = {
    "Rolling Terrain (2%–10% | 10' Major / 2' Minor) [VDOT CAD Default]": {
        "mode": "fixed",
        "minor": 2.0,
        "major": 10.0,
        "desc": "Standard CAD Default: General roadway design, 50-scale plan/profile sheets, and corridor displays."
    },
    "Auto-Detect Terrain Slope from DEM (VDOT 0–2% Flat | 2–10% Rolling | >10% Steep)": {
        "mode": "auto",
        "minor": 2.0,
        "major": 10.0,
        "desc": "Computes median terrain slope (%) from the DEM and automatically applies VDOT Flat, Rolling, or Steep intervals."
    },
    "Flat Terrain (0%–2% | 5' Major / 1' Minor)": {
        "mode": "fixed",
        "minor": 1.0,
        "major": 5.0,
        "desc": "Low-slope site grading, SWM basins, ditch flowlines, ADA curb ramps, and 1\"=25' plan sheets."
    },
    "Flat Terrain Alternate (0%–2% | 2' Major / 1' Minor)": {
        "mode": "fixed",
        "minor": 1.0,
        "major": 2.0,
        "desc": "Ultra-flat site grading, SWM basins, ditch flowlines, and detailed 1\"=25' plan sheets."
    },
    "Mountainous / Steep (>10% | 10' Major / 5' Minor)": {
        "mode": "fixed",
        "minor": 5.0,
        "major": 10.0,
        "desc": "Steep cuts/fills and mountain locations to prevent dense contour lines from obscuring plan graphics."
    },
    "Mountainous / Steep Alternate (>10% | 20' Major / 5' Minor)": {
        "mode": "fixed",
        "minor": 5.0,
        "major": 20.0,
        "desc": "Extreme mountain relief to prevent dense contour lines from obscuring other plan graphics."
    },
    "Custom User Interval": {
        "mode": "custom",
        "minor": 1.0,
        "major": 5.0,
        "desc": "Manual override: set custom Minor and Major contour intervals in US Survey Feet."
    }
}

# ==============================================================================
# CONFIGURABLE API ENDPOINTS & CONSTANTS
# ==============================================================================

USGS_TNM_API_URL = "https://tnmaccess.nationalmap.gov/api/v1/products"

USGS_DATASETS = {
    "LiDAR Point Cloud (LAZ/LAS)": "Lidar Point Cloud (LPC)",
    "1m Digital Elevation Model (DEM)": "Digital Elevation Model (DEM) 1 meter"
}

# VGIN "Download Tile Grid" layer that powers the official Virginia LiDAR Download Application.
VGIN_LIDAR_REST_URL = (
    "https://vginmaps.vdem.virginia.gov/arcgis/rest/services/"
    "Download/Virginia_LiDAR_Downloads/MapServer/1/query"
)
# Sibling layers of the same MapServer: 0 = Project Downloads, 2 = Download DEM Blocks.
VGIN_PROJECTS_LAYER_ID = 0
VGIN_DEM_BLOCKS_LAYER_ID = 2
# Official VGIN "Virginia LiDAR Download Application" (ArcGIS Experience) built on the service above.
VGIN_LIDAR_APP_URL = "https://vgin.vdem.virginia.gov/apps/228bf3569142407bbaa5e178d329e1bc/explore"

# Level names for DGN elements
INDEX_LEVEL_NAME = "SURVEY_LiDAR_Index"
POINTCLOUD_LEVEL_NAME = "SURVEY_LiDAR_PointCloud"
RASTER_DEM_LEVEL_NAME = "SURVEY_LiDAR_DEM_Raster"
FENCE_CLIP_LEVEL_NAME = "SURVEY_LiDAR_ClipBoundary"
CONTOUR_MAJOR_LEVEL_NAME = "GIS_USGS_MAJOR_INDEX"
CONTOUR_MAJOR_TEXT_LEVEL_NAME = "GIS_USGS_MAJOR_INDEX_TEXT"
CONTOUR_MINOR_LEVEL_NAME = "GIS_USGS_MINOR_INDEX"
CONTOUR_MINOR_TEXT_LEVEL_NAME = "GIS_USGS_MINOR_INDEX_TEXT"
CONTOUR_TEXT_WEIGHT = 1

# Names offered in the contour Level dropdowns (any other name can still be typed).
CONTOUR_LEVEL_CHOICES = (
    CONTOUR_MAJOR_LEVEL_NAME, CONTOUR_MAJOR_TEXT_LEVEL_NAME,
    CONTOUR_MINOR_LEVEL_NAME, CONTOUR_MINOR_TEXT_LEVEL_NAME,
    "GIS_USGS_LIDAR_MAJOR_INDEX", "GIS_USGS_LIDAR_MAJOR_INDEX_TEXT",
    "GIS_USGS_LIDAR_MINOR_INDEX", "GIS_USGS_LIDAR_MINOR_INDEX_TEXT",
    "GIS_USGS_DEM_MAJOR_INDEX", "GIS_USGS_DEM_MAJOR_INDEX_TEXT",
    "GIS_USGS_DEM_MINOR_INDEX", "GIS_USGS_DEM_MINOR_INDEX_TEXT",
)
# Levels used by earlier versions; still cleared by "Remove previous contours".
LEGACY_CONTOUR_LEVEL_NAMES = (
    "SURVEY_LiDAR_Contours_Major", "SURVEY_LiDAR_Contours_Minor",
    "SURVEY_LiDAR_Contours_Text", "SURVEY_LiDAR_Contours_Text_Mask",
)

# Contour symbology rows: key -> (caption, default level, default color, default line style, default weight)
CONTOUR_SYMBOLOGY_ROWS = (
    ("major_line", "Major contours", CONTOUR_MAJOR_LEVEL_NAME, CONTOUR_MAJOR_COLOR, "0", CONTOUR_MAJOR_WEIGHT),
    ("major_text", "Major labels", CONTOUR_MAJOR_TEXT_LEVEL_NAME, CONTOUR_MAJOR_COLOR, "0", CONTOUR_TEXT_WEIGHT),
    ("minor_line", "Minor contours", CONTOUR_MINOR_LEVEL_NAME, CONTOUR_MINOR_COLOR, "0", CONTOUR_MINOR_WEIGHT),
    ("minor_text", "Minor labels", CONTOUR_MINOR_TEXT_LEVEL_NAME, CONTOUR_MINOR_COLOR, "0", CONTOUR_TEXT_WEIGHT),
)


def default_contour_symbology() -> dict:
    """{row_key: {"level", "color", "style", "weight"}} using the GIS_USGS defaults."""
    return {key: {"level": lvl, "color": clr, "style": ls, "weight": wt}
            for key, _cap, lvl, clr, ls, wt in CONTOUR_SYMBOLOGY_ROWS}


# ==============================================================================
# HELPER FUNCTIONS: MICROSTATION LOGGING & GEOMETRY
# ==============================================================================

_MAIN_THREAD_ID = threading.get_ident()
_pending_notifications = []
_pending_lock = threading.Lock()


def _call_str(fn, text, *args):
    """MicroStation 2026 bindings take Python str where older ones took WString; try both."""
    try:
        return fn(str(text), *args)
    except TypeError:
        return fn(WString(str(text)), *args)


def _post_notification(brief_msg: str, detailed_msg: str, msg_type):
    for wrap in (str, WString):
        try:
            msg_detail = NotifyMessageDetails(
                msg_type,
                wrap(brief_msg),
                wrap(detailed_msg),
                0,
                OutputMessageAlert.eNone
            )
            NotificationManager.OutputMessage(msg_detail)
            return
        except Exception:
            continue


def _console_print(text: str):
    try:
        print(text)
    except Exception:
        pass


def flush_pending_notifications():
    """Called on the main thread to deliver messages logged from worker threads."""
    try:
        with _pending_lock:
            queued = list(_pending_notifications)
            _pending_notifications.clear()
        for brief_msg, detailed_msg, msg_type in queued:
            _console_print(f"[VA LiDAR] {brief_msg} | {detailed_msg}")
            _post_notification(brief_msg, detailed_msg, msg_type)
    except Exception:
        pass


def log_message(brief_msg: str, detailed_msg: str = "", msg_type=OutputMessagePriority.eInfo):
    # MicroStation's console and APIs are not thread-safe: worker threads queue for the UI thread.
    if threading.get_ident() != _MAIN_THREAD_ID:
        with _pending_lock:
            _pending_notifications.append((brief_msg, detailed_msg, msg_type))
        return
    _console_print(f"[VA LiDAR] {brief_msg} | {detailed_msg}")
    _post_notification(brief_msg, detailed_msg, msg_type)


ERROR_LOG_PATH = os.path.join(
    os.environ.get("TEMP") or os.path.expanduser("~"), "VA_LiDAR_Downloader_error.log"
)


def write_error_log(context: str, tb_text: str):
    try:
        with open(ERROR_LOG_PATH, "a", encoding="utf-8") as fh:
            fh.write(f"\n===== {time.strftime('%Y-%m-%d %H:%M:%S')} | {context} =====\n{tb_text}\n")
    except Exception:
        pass


RUN_LOG_PATH = os.path.join(
    os.environ.get("TEMP") or os.path.expanduser("~"), "VA_LiDAR_Downloader_run.log"
)


def trace(msg: str):
    """Always-on workflow trace so silent no-op runs can be diagnosed afterwards."""
    try:
        with open(RUN_LOG_PATH, "a", encoding="utf-8") as fh:
            fh.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} [{threading.current_thread().name}] {msg}\n")
    except Exception:
        pass


def report_exception(context: str, exc_type=None, exc_value=None, exc_tb=None) -> str:
    """Logs a traceback to file + Message Center without ever raising."""
    import traceback
    try:
        if exc_type is None:
            exc_type, exc_value, exc_tb = sys.exc_info()
        tb_text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
    except Exception:
        tb_text = repr(exc_value)
    write_error_log(context, tb_text)
    try:
        log_message(
            f"VA LiDAR error in {context}: {exc_value}",
            f"{tb_text}\nFull log: {ERROR_LOG_PATH}",
            OutputMessagePriority.eError
        )
    except Exception:
        pass
    return f"{exc_type.__name__ if exc_type else 'Error'}: {exc_value}"


def install_crash_guard():
    """
    PyQt5 aborts the host process (qFatal -> MicroStation crash) when a Python exception escapes
    a Qt slot while the default sys.excepthook is active. Route those exceptions to a log instead.
    """
    def _hook(exc_type, exc_value, exc_tb):
        report_exception("Qt callback", exc_type, exc_value, exc_tb)

    sys.excepthook = _hook
    try:
        def _thread_hook(args):
            report_exception(f"thread {getattr(args.thread, 'name', '?')}",
                             args.exc_type, args.exc_value, args.exc_traceback)
        threading.excepthook = _thread_hook
    except Exception:
        pass


def safe_slot(fn):
    """Wraps a dialog slot so any exception is reported and the UI is reset instead of crashing."""
    import functools
    import inspect
    try:
        params = list(inspect.signature(fn).parameters.values())[1:]
        accepts_var = any(p.kind == p.VAR_POSITIONAL for p in params)
        n_pos = len([p for p in params if p.kind in (p.POSITIONAL_ONLY, p.POSITIONAL_OR_KEYWORD)])
    except Exception:
        accepts_var, n_pos = True, 0

    @functools.wraps(fn)
    def wrapper(self, *args):
        # Qt passes extra signal args (e.g. clicked(bool)); trim to what the slot accepts.
        call_args = args if accepts_var else args[:n_pos]
        try:
            return fn(self, *call_args)
        except Exception:
            msg = report_exception(fn.__name__)
            try:
                if hasattr(self, "_set_busy"):
                    self._set_busy(False)
                if hasattr(self, "progress_bar"):
                    self.progress_bar.setRange(0, 100)
                    self.progress_bar.setValue(0)
                if hasattr(self, "status_label"):
                    self.status_label.setText(f"Error: {msg}")
                QMessageBox.critical(
                    self, "VA LiDAR Downloader Error",
                    f"An error occurred in '{fn.__name__}':\n\n{msg}\n\n"
                    f"Details were written to:\n{ERROR_LOG_PATH}"
                )
            except Exception:
                pass
            return None
    return wrapper


def _has_pillow() -> bool:
    try:
        import PIL.Image  # noqa: F401
        return True
    except ImportError:
        return False


HAS_PILLOW = _has_pillow()


def get_raster_engine_status() -> str:
    if HAS_RASTERIO:
        return "rasterio"
    if HAS_OSGEO_GDAL:
        return "osgeo.gdal"
    if HAS_GDALWARP_CLI:
        return "gdalwarp CLI"
    if HAS_PILLOW:
        return "Pillow (read-only)"
    return "None (Install 'rasterio')"


def get_pointcloud_engine_status() -> str:
    if HAS_LASPY:
        return "laspy"
    if HAS_PDAL_CLI:
        return "PDAL CLI"
    return "None (Install 'laspy[lazrs]')"


def get_contour_engine_status() -> str:
    if HAS_RASTERIO and HAS_CONTOURPY:
        return "rasterio + contourpy"
    if HAS_RASTERIO and HAS_MATPLOTLIB:
        return "rasterio + matplotlib"
    if HAS_OSGEO_GDAL:
        return "osgeo.gdal.ContourGenerate"
    if HAS_CONTOURPY or HAS_MATPLOTLIB:
        return "contourpy" if HAS_CONTOURPY else "matplotlib"
    return "None (Install 'contourpy' or 'matplotlib')"


def _factor_value(res) -> float:
    """UnitDefinition.GetConversionFactorFrom returns (status, factor) in MSPy; accept a bare float too."""
    if isinstance(res, (tuple, list)):
        if len(res) >= 2 and int(res[0]) != 0:
            raise ValueError("Units are not comparable")
        return float(res[-1])
    return float(res)


def get_uor_per_master(model_info) -> float:
    """UORs per master unit. ModelInfo.GetUorPerMaster() is not exposed in MicroStation 2026 MSPy."""
    legacy = getattr(model_info, "GetUorPerMaster", None)
    if callable(legacy):
        try:
            return float(legacy())
        except Exception:
            pass
    try:
        # master = storage * factor  ->  UOR/master = UOR/storage / factor
        factor = _factor_value(model_info.GetMasterUnit().GetConversionFactorFrom(model_info.GetStorageUnit()))
        if factor > 0:
            return float(model_info.GetUorPerStorage()) / factor
    except Exception:
        pass
    try:
        meters_per_master = _factor_value(
            UnitDefinition.GetStandardUnit(StandardUnit.eMetricMeters).GetConversionFactorFrom(model_info.GetMasterUnit())
        )
        return float(model_info.GetUorPerMeter()) * meters_per_master
    except Exception:
        return 1.0


def get_active_model_and_uor():
    activemodel = ISessionMgr.GetActiveDgnModelRef()
    if activemodel is None:
        return None, None, 1.0
    dgn_model = activemodel.GetDgnModel()
    dgn_file = dgn_model.GetDgnFile()
    uor_per_master = get_uor_per_master(dgn_model.GetModelInfo())
    return dgn_model, dgn_file, uor_per_master


def get_global_origin(dgn_model) -> tuple:
    """Global origin (UORs). Master coordinates = (UOR - GO) / uor_per_master."""
    try:
        go = dgn_model.GetModelInfo().GetGlobalOrigin()
        return float(go.x), float(go.y), float(go.z)
    except Exception:
        return 0.0, 0.0, 0.0


def master_to_uor(x: float, y: float, z: float, uor_per_master: float, origin: tuple) -> DPoint3d:
    return DPoint3d(
        float(x) * uor_per_master + origin[0],
        float(y) * uor_per_master + origin[1],
        float(z) * uor_per_master + origin[2]
    )


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", str(name)).strip(" .")
    return cleaned[:150] or "tile"


# ------------------------------------------------------------------ UNIT / CRS HELPERS
def get_uor_per_meter(dgn_model) -> float:
    """UORs per meter derived from the model's working units (no longer assumes master units = ftUS)."""
    model_info = dgn_model.GetModelInfo()
    try:
        value = float(model_info.GetUorPerMeter())
        if value > 0:
            return value
    except Exception:
        pass
    return get_uor_per_master(model_info) * METERS_TO_US_SURVEY_FEET


def crs_meters_per_unit(crs_like) -> float:
    """Meters per horizontal unit of a projected CRS (1.0 for metric or when undeterminable)."""
    if not HAS_PYPROJ or crs_like is None:
        return 1.0
    try:
        crs = CRS.from_user_input(crs_like)
        if crs.is_compound and crs.sub_crs_list:
            crs = crs.sub_crs_list[0]
        if crs.is_projected and crs.axis_info:
            return float(crs.axis_info[0].unit_conversion_factor) or 1.0
    except Exception:
        pass
    return 1.0


def z_to_ftus_factor(crs_like) -> float:
    """
    Multiplier that converts the elevation unit of `crs_like` to US Survey Feet.
    Uses the vertical CRS when present; a projected feet CRS without a vertical component is
    assumed to carry Z in the same unit (LiDAR delivery convention); otherwise meters.
    """
    if not HAS_PYPROJ or crs_like is None:
        return METERS_TO_US_SURVEY_FEET
    try:
        crs = CRS.from_user_input(crs_like)
        meters_per_unit = 1.0
        if crs.is_compound and len(crs.sub_crs_list) > 1:
            meters_per_unit = float(crs.sub_crs_list[1].axis_info[0].unit_conversion_factor)
        elif crs.is_vertical and crs.axis_info:
            meters_per_unit = float(crs.axis_info[0].unit_conversion_factor)
        elif crs.is_projected and crs.axis_info:
            meters_per_unit = float(crs.axis_info[0].unit_conversion_factor)
        return meters_per_unit * METERS_TO_US_SURVEY_FEET
    except Exception:
        return METERS_TO_US_SURVEY_FEET


def get_dgn_epsg(dgn_model):
    """EPSG string of the model's geographic coordinate system, or None."""
    try:
        gcs = DgnGCS.FromModel(dgn_model, True)
        if gcs is None or not gcs.IsValid():
            return None
        for args in ((False,), ()):
            try:
                code = int(gcs.GetEPSGCode(*args))
                if code > 0:
                    return f"EPSG:{code}"
            except Exception:
                continue
    except Exception:
        pass
    return None


def get_placement_context(target_epsg: str) -> dict:
    """
    Describes how coordinates expressed in `target_epsg` map into the active DGN:
      - reprojects into the DGN's own GCS when it differs from the target CRS
      - converts horizontal units -> US Survey Feet, and ftUS -> UORs via the model's working units
    Contour/label geometry is computed in ftUS space and placed with uor_per_ft.
    """
    dgn_model, _, _ = get_active_model_and_uor()
    ctx = {"transformer": None, "xy_to_ft": 1.0, "uor_per_ft": 1.0, "origin": (0.0, 0.0, 0.0),
           "placement_crs": target_epsg, "note": ""}
    if dgn_model is None:
        return ctx

    uor_per_meter = get_uor_per_meter(dgn_model)
    ctx["uor_per_ft"] = uor_per_meter * US_SURVEY_FOOT_IN_METERS
    ctx["origin"] = get_global_origin(dgn_model)

    dgn_epsg = get_dgn_epsg(dgn_model)
    placement_crs = target_epsg
    if dgn_epsg and HAS_PYPROJ:
        try:
            if CRS.from_user_input(dgn_epsg) != CRS.from_user_input(target_epsg):
                ctx["transformer"] = Transformer.from_crs(target_epsg, dgn_epsg, always_xy=True)
                placement_crs = dgn_epsg
                ctx["note"] = f"Reprojected {target_epsg} -> DGN GCS {dgn_epsg}"
        except Exception:
            pass
    ctx["placement_crs"] = placement_crs
    ctx["xy_to_ft"] = crs_meters_per_unit(placement_crs) / US_SURVEY_FOOT_IN_METERS
    return ctx


def target_coords_to_ft(coords, ctx: dict) -> list:
    """Target-CRS (x, y) list -> placement-CRS coordinates expressed in US Survey Feet."""
    if not coords:
        return []
    xs = [float(c[0]) for c in coords]
    ys = [float(c[1]) for c in coords]
    if ctx.get("transformer") is not None:
        xs, ys = ctx["transformer"].transform(xs, ys)
    k = ctx.get("xy_to_ft", 1.0)
    return [(x * k, y * k) for x, y in zip(xs, ys)]


def uor_range_to_wgs84(low_uor: DPoint3d, high_uor: DPoint3d, fallback_epsg: str = "EPSG:2284"):
    dgn_model, _, uor_per_master = get_active_model_and_uor()
    if dgn_model is None:
        raise RuntimeError("No active DGN model found.")

    dgn_gcs = DgnGCS.FromModel(dgn_model, True)
    if dgn_gcs is not None and dgn_gcs.IsValid():
        # Convert all 4 corners: projected grids are not axis-aligned with lat/lon.
        lons, lats = [], []
        for cx in (low_uor.x, high_uor.x):
            for cy in (low_uor.y, high_uor.y):
                ll = GeoPoint()
                dgn_gcs.LatLongFromUors(ll, DPoint3d(cx, cy, low_uor.z))
                lons.append(ll.longitude)
                lats.append(ll.latitude)

        min_lon, max_lon = min(lons), max(lons)
        min_lat, max_lat = min(lats), max(lats)

        return (min_lon, min_lat, max_lon, max_lat), "MicroStation DgnGCS"

    if HAS_PYPROJ:
        go_x, go_y, _ = get_global_origin(dgn_model)
        # UOR -> meters -> fallback CRS units (master units are no longer assumed to be ftUS)
        uor_per_unit = get_uor_per_meter(dgn_model) * crs_meters_per_unit(fallback_epsg)
        min_x = (min(low_uor.x, high_uor.x) - go_x) / uor_per_unit
        min_y = (min(low_uor.y, high_uor.y) - go_y) / uor_per_unit
        max_x = (max(low_uor.x, high_uor.x) - go_x) / uor_per_unit
        max_y = (max(low_uor.y, high_uor.y) - go_y) / uor_per_unit

        transformer = Transformer.from_crs(fallback_epsg, "EPSG:4326", always_xy=True)
        # Transform all 4 corners: projected grids are not axis-aligned with lat/lon
        corners = [transformer.transform(cx, cy) for cx in (min_x, max_x) for cy in (min_y, max_y)]
        min_lon = min(c[0] for c in corners)
        max_lon = max(c[0] for c in corners)
        min_lat = min(c[1] for c in corners)
        max_lat = max(c[1] for c in corners)

        return (min_lon, min_lat, max_lon, max_lat), f"pyproj ({fallback_epsg})"

    raise RuntimeError(
        "No Geographic Coordinate System (GCS) is assigned to the active DGN, "
        "and 'pyproj' is not installed for fallback reprojection."
    )


def get_model_extents_wgs84(fallback_epsg: str = "EPSG:2284"):
    dgn_model, _, _ = get_active_model_and_uor()
    if dgn_model is None:
        raise RuntimeError("No active DGN model found.")

    range_result = DRange3d()
    status = dgn_model.GetRange(range_result)
    if status != BentleyStatus.eSUCCESS or range_result.IsNull():
        raise RuntimeError(
            "Active model contains no graphical elements to compute a bounding box. "
            "Draw a boundary box, place a fence, or reference your project geometry first."
        )

    bbox, crs_method = uor_range_to_wgs84(range_result.low, range_result.high, fallback_epsg)
    return bbox, f"Model Extents via {crs_method}", (range_result.low, range_result.high)


def get_active_fence_uor_range() -> DRange3d:
    fence_mgr = FenceManager.GetManager()
    if fence_mgr is None or not fence_mgr.IsFenceActive():
        raise RuntimeError(
            "No active MicroStation Fence detected. "
            "Please place a Fence in your active view first, then click 'Use Active Fence'."
        )

    fence_range = DRange3d()
    got_range = False

    # MicroStation 2026: FenceParams.Create / FenceManager.GetFenceRange no longer exist, and the
    # FenceParams clip-vector range is in clip-local coordinates. GetFencePoints returns the fence
    # vertices in model UORs, which is what the downstream WGS84/CRS conversion expects.
    try:
        fence_pts = DPoint3dArray()
        fence_mgr.GetFencePoints(fence_pts)
        for pt in fence_pts:
            fence_range.Extend(pt)
        got_range = len(fence_pts) >= 2 and not fence_range.IsNull()
    except Exception:
        pass

    if not got_range:
        try:
            if hasattr(fence_mgr, "GetFenceRange"):
                status = fence_mgr.GetFenceRange(fence_range)
                got_range = (status == BentleyStatus.eSUCCESS and not fence_range.IsNull())
        except Exception:
            pass

    if not got_range or fence_range.IsNull():
        raise RuntimeError(
            "An active fence was detected, but its coordinates could not be read. "
            "Place a block fence in a view of the active model and try again."
        )

    return fence_range


def get_fence_signature():
    """Rounded fence vertices (or None when no fence is active) — used to detect a newly placed fence."""
    try:
        fence_mgr = FenceManager.GetManager()
        if fence_mgr is None or not fence_mgr.IsFenceActive():
            return None
        pts = DPoint3dArray()
        fence_mgr.GetFencePoints(pts)
        sig = tuple((round(p.x, 1), round(p.y, 1)) for p in pts)
        return sig or ("active",)
    except Exception:
        return None


def get_fence_status():
    """Returns (is_set, size_text) for the live MicroStation fence, size in master units."""
    if get_fence_signature() is None:
        return False, ""
    try:
        rng = get_active_fence_uor_range()
        uor = get_active_model_and_uor()[2] or 1.0
        w = abs(rng.high.x - rng.low.x) / uor
        h = abs(rng.high.y - rng.low.y) / uor
        return True, f"{w:,.0f} × {h:,.0f} ft"
    except Exception:
        return True, ""


def get_fence_extents_wgs84(fallback_epsg: str = "EPSG:2284"):
    fence_range = get_active_fence_uor_range()
    bbox, crs_method = uor_range_to_wgs84(fence_range.low, fence_range.high, fallback_epsg)
    return bbox, f"Active Fence via {crs_method}", (fence_range.low, fence_range.high)


def ensure_level_exists(dgn_file, dgn_model, level_name: str, color_idx: int = 4, weight: int = 1) -> int:
    try:
        return _ensure_level_exists(dgn_file, level_name, color_idx, weight)
    except Exception:
        report_exception(f"ensure_level_exists('{level_name}')")
        return LEVEL_DEFAULT_LEVEL_ID


def _ensure_level_exists(dgn_file, level_name: str, color_idx: int, weight: int) -> int:
    level_cache = dgn_file.GetLevelCache()
    level_handle = _call_str(level_cache.GetLevelByName, level_name)

    if not level_handle.IsValid():
        edit_handle = _call_str(level_cache.CreateLevel, level_name, LEVEL_NULL_CODE, LEVEL_NULL_ID)
        if edit_handle.IsValid():
            # SetByLevelColor expects a LevelDefinitionColor, not an element color id.
            try:
                edit_handle.SetByLevelColor(LevelDefinitionColor(color_idx, dgn_file))
            except Exception:
                pass
            try:
                edit_handle.SetByLevelWeight(weight)
            except Exception:
                pass
            level_cache.Write()
            return edit_handle.GetLevelId()
        return LEVEL_DEFAULT_LEVEL_ID

    return level_handle.GetLevelId()


TILE_INDEX_COLOR = 3  # red


def tile_index_label(tile_title: str) -> str:
    """Short map-index number for a tile, e.g. 'G65' (USGS LPC), 'x35y406' (USGS 1 m DEM), or the VGIN tile name."""
    title = str(tile_title or "")
    base = os.path.splitext(os.path.basename(title.split(" (")[0]))[0]
    for pat in (r"(x\d+y\d+)", r"_([A-Z]{1,2}\d{1,4})_(?:LAS|LAZ)(?=_|$)", r"_([ns]\d{2}[ew]\d{3})(?=_|$)",
                r"_([A-Z]{1,2}\d{1,4})$"):
        m = re.search(pat, base, re.IGNORECASE)
        if m:
            return m.group(1)
    if base.startswith("VGIN_Tile_"):
        return base[len("VGIN_Tile_"):] or base
    return base[-20:] if len(base) > 20 else base


def draw_tile_footprint_in_dgn(bbox_wgs84, tile_title: str, fallback_epsg: str = "EPSG:2284"):
    if not bbox_wgs84 or len(bbox_wgs84) != 4:
        return

    dgn_model, dgn_file, uor_per_master = get_active_model_and_uor()
    if dgn_model is None:
        return

    min_lon, min_lat, max_lon, max_lat = bbox_wgs84
    corners_ll = [
        (min_lon, min_lat),
        (max_lon, min_lat),
        (max_lon, max_lat),
        (min_lon, max_lat),
        (min_lon, min_lat)
    ]

    pts_uor = DPoint3dArray()
    try:
        dgn_gcs = DgnGCS.FromModel(dgn_model, True)
    except Exception:
        dgn_gcs = None

    if dgn_gcs is not None and dgn_gcs.IsValid():
        for lon, lat in corners_ll:
            gp = GeoPoint()
            gp.longitude = float(lon)
            gp.latitude = float(lat)
            gp.elevation = 0.0
            uor_pt = DPoint3d()
            dgn_gcs.UorsFromLatLong(uor_pt, gp)
            pts_uor.append(uor_pt)
    elif HAS_PYPROJ:
        transformer = Transformer.from_crs("EPSG:4326", fallback_epsg, always_xy=True)
        origin = get_global_origin(dgn_model)
        uor_per_unit = get_uor_per_meter(dgn_model) * crs_meters_per_unit(fallback_epsg)
        for lon, lat in corners_ll:
            mx, my = transformer.transform(lon, lat)
            pts_uor.append(master_to_uor(mx, my, 0.0, uor_per_unit, origin))
    else:
        return

    eeh = EditElementHandle()
    status = ShapeHandler.CreateShapeElement(eeh, None, pts_uor, dgn_model.Is3d(), dgn_model)
    if status != BentleyStatus.eSUCCESS or not eeh.IsValid():
        raise RuntimeError(f"ShapeHandler.CreateShapeElement failed for '{tile_title}' (status {status})")
    level_id = None
    try:
        level_id = ensure_level_exists(dgn_file, dgn_model, INDEX_LEVEL_NAME, color_idx=TILE_INDEX_COLOR, weight=2)
        prop_setter = ElementPropertiesSetter()
        prop_setter.SetLevel(level_id)
        prop_setter.SetColor(TILE_INDEX_COLOR)
        prop_setter.SetWeight(2)
        prop_setter.Apply(eeh)
    except Exception:
        pass  # Keep the footprint on the active level rather than failing.
    eeh.AddToModel()

    # Index-number label centred in the footprint, sized to ~1/12 of the tile's shorter side.
    label = tile_index_label(tile_title)
    if label and level_id is not None:
        try:
            pts = [pts_uor[i] for i in range(4)]
            xs = [p.x for p in pts]
            ys = [p.y for p in pts]
            zs = [p.z for p in pts]
            center = DPoint3d(sum(xs) / 4.0, sum(ys) / 4.0, sum(zs) / 4.0)
            height_uor = max(min(max(xs) - min(xs), max(ys) - min(ys)) / 12.0, 1.0)
            identity = RotMatrix.FromRowValues(1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0)
            create_3d_text_element_in_dgn(
                label, center, identity, height_uor, level_id, dgn_model, dgn_file, 0.0, color=TILE_INDEX_COLOR
            )
        except Exception:
            report_exception(f"tile index label ({tile_title})")


# ==============================================================================
# 1. DEM GEOTIFF DISK CROPPING, MULTI-TILE MOSAICKING & VA STATE PLANE REPROJECTION
# ==============================================================================

def _dem_z_factor(path: str) -> float:
    """Source DEM elevation unit -> US Survey Feet multiplier (1.0 when already in ftUS)."""
    try:
        if HAS_RASTERIO:
            with rasterio.open(path) as src:
                if src.crs is not None:
                    return z_to_ftus_factor(src.crs.to_wkt())
        elif HAS_OSGEO_GDAL:
            ds = gdal.Open(path)
            wkt = ds.GetProjection() if ds is not None else ""
            ds = None
            if wkt:
                return z_to_ftus_factor(wkt)
    except Exception:
        pass
    return METERS_TO_US_SURVEY_FEET


def _apply_vertical_feet_conversion_rasterio(tif_path: str, factor: float = METERS_TO_US_SURVEY_FEET):
    if not os.path.exists(tif_path) or abs(factor - 1.0) < 1e-9:
        return
    if HAS_RASTERIO and HAS_NUMPY:
        with rasterio.open(tif_path, "r+") as ds:
            nodata = ds.nodata
            data = ds.read(1).astype(np.float32)
            if nodata is not None:
                valid_mask = ~np.isclose(data, nodata)
                data[valid_mask] = data[valid_mask] * factor
            else:
                data = data * factor
            ds.write(data.astype(ds.dtypes[0]), 1)
        return
    # GDAL-only environments previously skipped the Z conversion silently.
    if HAS_OSGEO_GDAL and HAS_NUMPY:
        ds = gdal.Open(tif_path, gdal.GA_Update)
        try:
            band = ds.GetRasterBand(1)
            nodata = band.GetNoDataValue()
            data = band.ReadAsArray().astype(np.float32)
            valid_mask = ~np.isclose(data, nodata) if nodata is not None else np.ones(data.shape, bool)
            data[valid_mask] = data[valid_mask] * factor
            band.WriteArray(data)
            band.FlushCache()
        finally:
            ds = None
    else:
        log_message(
            "Z conversion skipped",
            f"numpy + rasterio/GDAL required to convert {os.path.basename(tif_path)} to US Survey Feet.",
            OutputMessagePriority.eWarning
        )


def process_and_mosaic_dems_on_disk(
    dem_files: list,
    bbox_wgs84: tuple,
    target_epsg: str = "EPSG:2284",
    reproject_to_state_plane: bool = True,
    merge_mosaic: bool = True,
    convert_z_to_feet: bool = True,
    output_dir: str = ""
) -> list:
    if not dem_files:
        return []

    if not bbox_wgs84 or len(bbox_wgs84) != 4:
        return dem_files

    min_lon, min_lat, max_lon, max_lat = bbox_wgs84
    epsg_clean = target_epsg.replace(":", "")
    do_mosaic = merge_mosaic and len(dem_files) > 1
    out_folder = output_dir or os.path.dirname(dem_files[0])

    if HAS_RASTERIO and HAS_NUMPY:
        try:
            if do_mosaic:
                mosaic_out = os.path.join(
                    out_folder,
                    f"VA_DEM_Mosaic_Cropped_{epsg_clean if reproject_to_state_plane else 'Native'}.tif"
                )
                src_files = [rasterio.open(fp) for fp in dem_files]
                try:
                    src_crs = src_files[0].crs
                    nodata_val = src_files[0].nodata if src_files[0].nodata is not None else -999999.0

                    s_left, s_bottom, s_right, s_top = rio_transform_bounds(
                        "EPSG:4326", src_crs, min_lon, min_lat, max_lon, max_lat, densify_pts=21
                    )
                    buf_x = (s_right - s_left) * 0.02
                    buf_y = (s_top - s_bottom) * 0.02
                    merge_bounds = (s_left - buf_x, s_bottom - buf_y, s_right + buf_x, s_top + buf_y)

                    mosaic_arr, mosaic_trans = rio_merge(src_files, bounds=merge_bounds, nodata=nodata_val)
                    mosaic_band = mosaic_arr[0].astype(np.float32)

                    if convert_z_to_feet:
                        z_factor = _dem_z_factor(dem_files[0])
                        valid = ~np.isclose(mosaic_band, nodata_val)
                        mosaic_band[valid] = mosaic_band[valid] * z_factor

                    if reproject_to_state_plane:
                        dst_crs = CRS.from_user_input(target_epsg)
                        d_left, d_bottom, d_right, d_top = rio_transform_bounds(
                            "EPSG:4326", dst_crs, min_lon, min_lat, max_lon, max_lat, densify_pts=21
                        )
                        dst_transform, dst_width, dst_height = calculate_default_transform(
                            src_crs, dst_crs,
                            mosaic_band.shape[1], mosaic_band.shape[0],
                            *merge_bounds
                        )
                        res_x = abs(dst_transform.a)
                        res_y = abs(dst_transform.e)
                        dst_width = max(1, int(round((d_right - d_left) / res_x)))
                        dst_height = max(1, int(round((d_top - d_bottom) / res_y)))
                        dst_transform = rio_from_bounds(d_left, d_bottom, d_right, d_top, dst_width, dst_height)

                        dst_band = np.full((dst_height, dst_width), nodata_val, dtype=np.float32)
                        reproject(
                            source=mosaic_band,
                            destination=dst_band,
                            src_transform=mosaic_trans,
                            src_crs=src_crs,
                            src_nodata=nodata_val,
                            dst_transform=dst_transform,
                            dst_crs=dst_crs,
                            dst_nodata=nodata_val,
                            resampling=Resampling.bilinear
                        )

                        out_meta = src_files[0].meta.copy()
                        out_meta.update({
                            "driver": "GTiff",
                            "crs": dst_crs,
                            "transform": dst_transform,
                            "width": dst_width,
                            "height": dst_height,
                            "count": 1,
                            "dtype": "float32",
                            "nodata": nodata_val,
                            "compress": "lzw"
                        })
                        with rasterio.open(mosaic_out, "w", **out_meta) as dest:
                            dest.write(dst_band, 1)
                    else:
                        out_meta = src_files[0].meta.copy()
                        out_meta.update({
                            "driver": "GTiff",
                            "transform": mosaic_trans,
                            "width": mosaic_band.shape[1],
                            "height": mosaic_band.shape[0],
                            "count": 1,
                            "dtype": "float32",
                            "nodata": nodata_val,
                            "compress": "lzw"
                        })
                        with rasterio.open(mosaic_out, "w", **out_meta) as dest:
                            dest.write(mosaic_band, 1)
                finally:
                    for s in src_files:
                        s.close()

                log_message("Created Merged & Reprojected DEM Mosaic", mosaic_out)
                return [mosaic_out]

            else:
                processed_tifs = []
                for fp in dem_files:
                    base, _ = os.path.splitext(fp)
                    suffix = f"_cropped_{epsg_clean}" if reproject_to_state_plane else "_fence_cropped"
                    out_tif = f"{base}{suffix}.tif"

                    with rasterio.open(fp) as src:
                        src_crs = src.crs
                        nodata_val = src.nodata if src.nodata is not None else -999999.0
                        dst_crs = CRS.from_user_input(target_epsg) if reproject_to_state_plane else src_crs

                        d_left, d_bottom, d_right, d_top = rio_transform_bounds(
                            "EPSG:4326", dst_crs, min_lon, min_lat, max_lon, max_lat, densify_pts=21
                        )
                        dst_transform, dst_width, dst_height = calculate_default_transform(
                            src_crs, dst_crs, src.width, src.height, *src.bounds
                        )
                        res_x = abs(dst_transform.a)
                        res_y = abs(dst_transform.e)
                        dst_width = max(1, int(round((d_right - d_left) / res_x)))
                        dst_height = max(1, int(round((d_top - d_bottom) / res_y)))
                        dst_transform = rio_from_bounds(d_left, d_bottom, d_right, d_top, dst_width, dst_height)

                        dst_band = np.full((dst_height, dst_width), nodata_val, dtype=np.float32)
                        reproject(
                            source=rasterio.band(src, 1),
                            destination=dst_band,
                            src_transform=src.transform,
                            src_crs=src_crs,
                            src_nodata=nodata_val,
                            dst_transform=dst_transform,
                            dst_crs=dst_crs,
                            dst_nodata=nodata_val,
                            resampling=Resampling.bilinear
                        )

                        if convert_z_to_feet:
                            z_factor = _dem_z_factor(fp)
                            valid = ~np.isclose(dst_band, nodata_val)
                            dst_band[valid] = dst_band[valid] * z_factor

                        out_meta = src.meta.copy()
                        out_meta.update({
                            "driver": "GTiff",
                            "crs": dst_crs,
                            "transform": dst_transform,
                            "width": dst_width,
                            "height": dst_height,
                            "count": 1,
                            "dtype": "float32",
                            "nodata": nodata_val,
                            "compress": "lzw"
                        })
                        with rasterio.open(out_tif, "w", **out_meta) as dest:
                            dest.write(dst_band, 1)

                    processed_tifs.append(out_tif)
                return processed_tifs

        except Exception as rio_ex:
            log_message("rasterio DEM Processing Fallback", str(rio_ex), OutputMessagePriority.eWarning)

    if HAS_OSGEO_GDAL:
        try:
            warp_opts = {
                "format": "GTiff",
                "outputBounds": (min_lon, min_lat, max_lon, max_lat),
                "outputBoundsSRS": "EPSG:4326",
                "resampleAlg": "bilinear",
                "creationOptions": ["COMPRESS=LZW", "TILED=YES"]
            }
            if reproject_to_state_plane and target_epsg:
                warp_opts["dstSRS"] = target_epsg
                if HAS_PYPROJ:
                    tr = Transformer.from_crs("EPSG:4326", target_epsg, always_xy=True)
                    corners = [tr.transform(lo, la) for lo in (min_lon, max_lon) for la in (min_lat, max_lat)]
                    warp_opts["outputBounds"] = (
                        min(c[0] for c in corners), min(c[1] for c in corners),
                        max(c[0] for c in corners), max(c[1] for c in corners)
                    )
                    warp_opts["outputBoundsSRS"] = target_epsg

            if do_mosaic:
                mosaic_out = os.path.join(
                    out_folder,
                    f"VA_DEM_Mosaic_Cropped_{epsg_clean if reproject_to_state_plane else 'Native'}.tif"
                )
                ds = gdal.Warp(mosaic_out, dem_files, **warp_opts)
                ds = None
                if convert_z_to_feet:
                    _apply_vertical_feet_conversion_rasterio(mosaic_out, _dem_z_factor(dem_files[0]))
                return [mosaic_out]
            else:
                out_list = []
                for fp in dem_files:
                    base, _ = os.path.splitext(fp)
                    suffix = f"_cropped_{epsg_clean}" if reproject_to_state_plane else "_fence_cropped"
                    out_tif = f"{base}{suffix}.tif"
                    ds = gdal.Warp(out_tif, [fp], **warp_opts)
                    ds = None
                    if convert_z_to_feet:
                        _apply_vertical_feet_conversion_rasterio(out_tif, _dem_z_factor(fp))
                    out_list.append(out_tif)
                return out_list
        except Exception as gdal_ex:
            log_message("osgeo.gdal DEM Fallback", str(gdal_ex), OutputMessagePriority.eWarning)

    return dem_files


# ==============================================================================
# 2. VDOT CONTOUR GENERATION, LINE BREAKING & TEXT HALO MASKING
# ==============================================================================

def classify_vdot_terrain_intervals_from_dem(dem_path: str, z_factor: float = 1.0) -> tuple:
    """z_factor converts the DEM's stored elevation unit to US Survey Feet (1.0 = already ftUS)."""
    if not HAS_RASTERIO or not HAS_NUMPY or not os.path.exists(dem_path):
        return 2.0, 10.0, "Rolling Terrain (Default Fallback)", 5.0

    try:
        with rasterio.open(dem_path) as src:
            band = src.read(1).astype(np.float64)
            nodata = src.nodata
            res_x = abs(float(src.transform.a))
            res_y = abs(float(src.transform.e))

            mask = np.isnan(band) | (band < -10000.0) | (band > 50000.0)
            if nodata is not None:
                mask = mask | np.isclose(band, nodata)

            if np.all(mask) or res_x <= 0 or res_y <= 0:
                return 2.0, 10.0, "Rolling Terrain (Default Fallback)", 5.0

            horiz_to_ft = 1.0
            try:
                if src.crs is not None:
                    horiz_to_ft = crs_meters_per_unit(src.crs.to_wkt()) / US_SURVEY_FOOT_IN_METERS
            except Exception:
                pass

            # Normalize both horizontal spacing and Z to ftUS so slope % is unit-consistent.
            dx = res_x * horiz_to_ft
            dy = res_y * horiz_to_ft
            if abs(z_factor - 1.0) > 1e-9:
                band = band * z_factor

            band[mask] = np.nan
            gy, gx = np.gradient(band, dy, dx)
            slope_pct = np.sqrt(gx ** 2 + gy ** 2) * 100.0

            valid_slopes = slope_pct[~np.isnan(slope_pct)]
            if len(valid_slopes) == 0:
                return 2.0, 10.0, "Rolling Terrain (Default Fallback)", 5.0

            median_slope = float(np.median(valid_slopes))

            if median_slope < 2.0:
                return 1.0, 5.0, f"VDOT Flat Terrain (Median Slope: {median_slope:.1f}% < 2%)", median_slope
            elif median_slope <= 10.0:
                return 2.0, 10.0, f"VDOT Rolling Terrain (Median Slope: {median_slope:.1f}% [2%–10%])", median_slope
            else:
                return 5.0, 10.0, f"VDOT Mountainous / Steep (Median Slope: {median_slope:.1f}% > 10%)", median_slope

    except Exception as ex:
        log_message("VDOT Slope Auto-Detect Warning", str(ex), OutputMessagePriority.eWarning)
        return 2.0, 10.0, "Rolling Terrain (Default Fallback)", 5.0


def _smooth_dem_grid_numpy(arr: np.ndarray, nodata_mask: np.ndarray, passes: int = 2) -> np.ndarray:
    valid = ~nodata_mask
    if not np.any(valid):
        return arr

    filled = arr.copy()
    mean_val = float(np.mean(arr[valid]))
    filled[nodata_mask] = mean_val

    if HAS_SCIPY:
        smoothed = gaussian_filter(filled, sigma=1.0)
        smoothed[nodata_mask] = np.nan
        return smoothed

    out = filled
    for _ in range(passes):
        padded = np.pad(out, 1, mode="edge")
        h_blur = 0.25 * padded[:, :-2] + 0.50 * padded[:, 1:-1] + 0.25 * padded[:, 2:]
        out = 0.25 * h_blur[:-2, :] + 0.50 * h_blur[1:-1, :] + 0.25 * h_blur[2:, :]
    out[nodata_mask] = np.nan
    return out


def _interpolate_polyline_point(coords: list, seg_lengths: list, cum_dists: list, target_d: float) -> tuple:
    if target_d <= 0.0:
        return coords[0]
    if target_d >= cum_dists[-1]:
        return coords[-1]

    for i, seg_len in enumerate(seg_lengths):
        if seg_len <= 1e-6:
            continue
        if cum_dists[i] <= target_d <= cum_dists[i + 1]:
            t = (target_d - cum_dists[i]) / seg_len
            x = coords[i][0] + t * (coords[i + 1][0] - coords[i][0])
            y = coords[i][1] + t * (coords[i + 1][1] - coords[i][1])
            return (x, y)
    return coords[-1]


def split_polyline_by_label_gaps(coords: list, gaps: list) -> list:
    """
    Physically splits a polyline by omitting segments overlapping `gaps` [(gap_start_d, gap_end_d), ...].
    Returns list of sub-polyline vertex lists.
    """
    if not gaps or len(coords) < 2:
        return [coords]

    seg_lengths = []
    cum_dists = [0.0]
    for i in range(len(coords) - 1):
        d = math.hypot(coords[i + 1][0] - coords[i][0], coords[i + 1][1] - coords[i][1])
        seg_lengths.append(d)
        cum_dists.append(cum_dists[-1] + d)

    total_len = cum_dists[-1]
    sorted_gaps = sorted([(max(0.0, s), min(total_len, e)) for s, e in gaps if e > s])
    if not sorted_gaps:
        return [coords]

    # Merge overlapping gaps
    merged_gaps = []
    for s, e in sorted_gaps:
        if not merged_gaps or s > merged_gaps[-1][1]:
            merged_gaps.append([s, e])
        else:
            merged_gaps[-1][1] = max(merged_gaps[-1][1], e)

    # Build kept intervals
    kept_intervals = []
    cur_d = 0.0
    for gs, ge in merged_gaps:
        if gs > cur_d + 1.0:  # Minimum 1-ft visible contour segment
            kept_intervals.append((cur_d, gs))
        cur_d = max(cur_d, ge)
    if cur_d < total_len - 1.0:
        kept_intervals.append((cur_d, total_len))

    sub_polylines = []
    for int_s, int_e in kept_intervals:
        sub_pts = []
        p_start = _interpolate_polyline_point(coords, seg_lengths, cum_dists, int_s)
        sub_pts.append(p_start)

        for i, cd in enumerate(cum_dists):
            if int_s < cd < int_e:
                sub_pts.append(coords[i])

        p_end = _interpolate_polyline_point(coords, seg_lengths, cum_dists, int_e)
        if not (math.isclose(sub_pts[-1][0], p_end[0], abs_tol=1e-3) and math.isclose(sub_pts[-1][1], p_end[1], abs_tol=1e-3)):
            sub_pts.append(p_end)

        if len(sub_pts) >= 2:
            sub_polylines.append(sub_pts)

    return sub_polylines if sub_polylines else [coords]


def create_3d_text_halo_mask_shape(
    origin_uor: DPoint3d,
    theta: float,
    half_w_uor: float,
    half_h_uor: float,
    level_id: int,
    dgn_model,
    dgn_file,
    z_offset_uor: float = 0.0
) -> bool:
    """
    Creates a 3D rectangular wipeout / mask shape just beneath the text on the label level,
    filled with the view background color so it hides the
    contour linework behind the label in both light and dark view backgrounds.
    """
    try:
        cos_t = math.cos(theta)
        sin_t = math.sin(theta)

        # Local corner offsets
        local_corners = [
            (-half_w_uor, -half_h_uor),
            ( half_w_uor, -half_h_uor),
            ( half_w_uor,  half_h_uor),
            (-half_w_uor,  half_h_uor),
            (-half_w_uor, -half_h_uor)
        ]

        pts_uor = DPoint3dArray()
        for lx, ly in local_corners:
            rx = lx * cos_t - ly * sin_t
            ry = lx * sin_t + ly * cos_t
            pts_uor.append(DPoint3d(
                origin_uor.x + rx,
                origin_uor.y + ry,
                origin_uor.z - z_offset_uor
            ))

        eeh = EditElementHandle()
        if ShapeHandler.CreateShapeElement(eeh, None, pts_uor, dgn_model.Is3d(), dgn_model) == BentleyStatus.eSUCCESS:
            prop_setter = ElementPropertiesSetter()
            prop_setter.SetLevel(level_id)
            prop_setter.SetColor(HALO_FILL_COLOR)
            prop_setter.Apply(eeh)
            # Opaque solid fill via the shape handler's IAreaFillPropertiesEdit interface.
            try:
                handler = eeh.GetHandler()
                if hasattr(handler, "AddSolidFill"):
                    handler.AddSolidFill(eeh, HALO_FILL_COLOR, True)
            except Exception:
                pass
            return (eeh.AddToModel() == BentleyStatus.eSUCCESS)
    except Exception:
        pass
    return False


def create_3d_text_element_in_dgn(
    text_str: str,
    origin_uor: DPoint3d,
    rot_matrix: RotMatrix,
    height_uor: float,
    level_id: int,
    dgn_model,
    dgn_file,
    theta: float = 0.0,
    color: int = None,
    weight: int = None
) -> bool:
    """
    Creates a 3D text element centred on origin_uor, rotated by theta (radians) in plan.
    Size is set on the run properties in UORs: in 2026 the text style's height/justification
    use a different scale and are ignored for TextBlock placement.
    """
    try:
        text_style = DgnTextStyle.GetSettings(dgn_file)
        text_block = (TextBlock.Create(text_style, dgn_model) if hasattr(TextBlock, "Create")
                      else TextBlock(text_style, dgn_model))
        run_props = text_block.GetRunPropertiesForAdd()
        run_props.SetFontSize(DPoint2d(height_uor * 0.8, height_uor))
        text_block.SetRunPropertiesForAdd(run_props)
        text_block.SetOrientation(rot_matrix)
        _call_str(text_block.AppendText, text_str)

        # Nominal range is local to the user origin (top-left); shift so the label is centred.
        rng = text_block.GetNominalRange()
        cx = 0.5 * (rng.low.x + rng.high.x)
        cy = 0.5 * (rng.low.y + rng.high.y)
        c, s = math.cos(theta), math.sin(theta)
        text_block.SetUserOrigin(DPoint3d(origin_uor.x - (c * cx - s * cy),
                                          origin_uor.y - (s * cx + c * cy),
                                          origin_uor.z))

        eeh = EditElementHandle()
        # 2026 returns TextBlockToElementResult (Success == 0), not BentleyStatus.
        if int(TextHandlerBase.CreateElement(eeh, None, text_block)) == 0 and eeh.IsValid():
            prop_setter = ElementPropertiesSetter()
            prop_setter.SetLevel(level_id)
            if color is not None:
                prop_setter.SetColor(int(color))
            if weight is not None:
                prop_setter.SetWeight(int(weight))
            prop_setter.Apply(eeh)
            return (eeh.AddToModel() == BentleyStatus.eSUCCESS)
    except Exception as ex:
        global _TEXT_ERROR_LOGGED
        if not _TEXT_ERROR_LOGGED:
            _TEXT_ERROR_LOGGED = True
            log_message("Create Text Element Error", str(ex), OutputMessagePriority.eWarning)

    return False

_TEXT_ERROR_LOGGED = False


def process_major_contour_labeling_and_breaking(
    major_polylines: list,
    label_spacing_ft: float,
    text_height_ft: float,
    halo_padding_ft: float,
    mask_and_break_lines: bool,
    major_lvl_id: int,
    text_lvl_id: int,
    mask_lvl_id: int,
    dgn_model,
    dgn_file,
    uor_per_ft: float,
    label_major_contours: bool = True,
    origin: tuple = (0.0, 0.0, 0.0),
    major_color: int = None,
    line_weight: int = None,
    line_style: int = 0,
    text_color: int = None,
    text_weight: int = None
) -> tuple:
    """
    Processes one contour group (major or minor):
    1. Computes label locations and tangent angles.
    2. Calculates label footprint gaps [station - half_gap, station + half_gap].
    3. Physically splits contour polylines around each label footprint.
    4. Creates 3D text halo wipeouts and 3D elevation labels.
    5. Draws broken contour line segments into the DGN.
    Returns (line_elements_created, labels_placed_count).
    """
    if major_color is None:
        major_color = CONTOUR_MAJOR_COLOR
    if line_weight is None:
        line_weight = CONTOUR_MAJOR_WEIGHT
    if text_color is None:
        text_color = major_color
    is_3d = dgn_model.Is3d()
    height_uor = max(0.5, float(text_height_ft)) * uor_per_ft
    spacing_ft = max(50.0, float(label_spacing_ft))
    padding_ft = max(0.5, float(halo_padding_ft))

    char_width_ft = text_height_ft * 0.8
    major_elem_count = 0
    labels_placed = 0

    for elev, coords in major_polylines:
        if len(coords) < 2:
            continue

        if abs(elev - round(elev)) < 1e-3:
            elev_str = f"{int(round(elev))}"
        else:
            elev_str = f"{elev:.1f}"

        # Polyline lengths
        seg_lengths = []
        cum_dists = [0.0]
        for i in range(len(coords) - 1):
            d = math.hypot(coords[i + 1][0] - coords[i][0], coords[i + 1][1] - coords[i][1])
            seg_lengths.append(d)
            cum_dists.append(cum_dists[-1] + d)
        total_len = cum_dists[-1]

        if total_len < 80.0 or not label_major_contours:
            # Short knoll or labeling disabled: draw unbroken line without text
            sub_polys = [coords]
            label_data = []
        else:
            if total_len <= spacing_ft:
                target_stations = [total_len * 0.5]
            else:
                num_labels = max(1, int(total_len // spacing_ft))
                step = total_len / (num_labels + 1)
                target_stations = [step * (k + 1) for k in range(num_labels)]

            # Label box dimensions in survey feet
            text_box_len_ft = (len(elev_str) * char_width_ft) + (2.0 * padding_ft)
            half_box_len_ft = text_box_len_ft * 0.5
            half_box_h_ft = (text_height_ft * 0.5) + padding_ft

            label_data = []
            gaps = []

            for st in target_stations:
                pt = _interpolate_polyline_point(coords, seg_lengths, cum_dists, st)

                # Compute local tangent angle
                for i in range(len(seg_lengths)):
                    if seg_lengths[i] <= 1e-6:
                        continue
                    if cum_dists[i] <= st <= cum_dists[i + 1]:
                        dx = coords[i + 1][0] - coords[i][0]
                        dy = coords[i + 1][1] - coords[i][1]
                        theta = math.atan2(dy, dx)
                        break
                else:
                    theta = 0.0

                # Cartographic Bottom/Right Readability Rule
                if theta > (math.pi / 2.0):
                    theta -= math.pi
                elif theta < -(math.pi / 2.0):
                    theta += math.pi

                label_data.append((pt, theta, half_box_len_ft, half_box_h_ft))
                gaps.append((st - half_box_len_ft, st + half_box_len_ft))

            # Break contour line physically around label footprints
            if mask_and_break_lines:
                sub_polys = split_polyline_by_label_gaps(coords, gaps)
            else:
                sub_polys = [coords]

        # Draw Major Contour LineStrings (broken or continuous)
        z_uor = float(elev) * uor_per_ft + origin[2] if is_3d else 0.0
        for sub_c in sub_polys:
            if len(sub_c) < 2:
                continue
            pts_uor = DPoint3dArray()
            for xv, yv in sub_c:
                pts_uor.append(DPoint3d(float(xv) * uor_per_ft + origin[0],
                                        float(yv) * uor_per_ft + origin[1], z_uor))
            if _add_linestring_to_model(pts_uor, major_lvl_id, dgn_model, color=major_color,
                                        weight=line_weight, style=line_style):
                major_elem_count += 1

        # Place Text Labels & Halo Wipeout Shapes
        for (pt_x, pt_y), theta, half_w_ft, half_h_ft in label_data:
            origin_uor = DPoint3d(float(pt_x) * uor_per_ft + origin[0],
                                  float(pt_y) * uor_per_ft + origin[1], z_uor)

            # 1. 3D Halo Mask Wipeout Shape
            if mask_and_break_lines:
                create_3d_text_halo_mask_shape(
                    origin_uor, theta,
                    half_w_ft * uor_per_ft, half_h_ft * uor_per_ft,
                    mask_lvl_id, dgn_model, dgn_file,
                    z_offset_uor=(0.01 * uor_per_ft) if is_3d else 0.0
                )

            # 2. 3D Elevation Text Element
            rot_matrix = RotMatrix.FromRowValues(
                math.cos(theta), -math.sin(theta), 0.0,
                math.sin(theta),  math.cos(theta), 0.0,
                0.0,              0.0,             1.0
            )
            if create_3d_text_element_in_dgn(
                elev_str, origin_uor, rot_matrix, height_uor, text_lvl_id, dgn_model, dgn_file, theta,
                color=text_color, weight=text_weight
            ):
                labels_placed += 1

    return major_elem_count, labels_placed


def _contours_via_gdal(dem_path: str, minor_interval_ft: float, target_epsg: str, z_factor: float = 1.0) -> list:
    """Returns [(elev_ft, [(x, y), ...]), ...] in target_epsg coordinates using gdal.ContourGenerate."""
    src_ds = gdal.Open(dem_path)
    try:
        band = src_ds.GetRasterBand(1)
        nodata = band.GetNoDataValue()
        mem_drv = ogr.GetDriverByName("Memory")
        mem_ds = mem_drv.CreateDataSource("contours")
        srs = osr.SpatialReference()
        if src_ds.GetProjection():
            srs.ImportFromWkt(src_ds.GetProjection())
        layer = mem_ds.CreateLayer("contour", srs, ogr.wkbLineString)
        layer.CreateField(ogr.FieldDefn("ID", ogr.OFTInteger))
        layer.CreateField(ogr.FieldDefn("ELEV", ogr.OFTReal))
        # Interval is expressed in the raster's native Z unit, then labelled back in ftUS.
        gdal.ContourGenerate(
            band, float(minor_interval_ft) / z_factor, 0.0, [],
            1 if nodata is not None else 0, nodata if nodata is not None else 0.0,
            layer, 0, 1
        )

        transformer = None
        if HAS_PYPROJ and src_ds.GetProjection():
            src_crs = CRS.from_wkt(src_ds.GetProjection())
            dst_crs = CRS.from_user_input(target_epsg)
            if src_crs != dst_crs:
                transformer = Transformer.from_crs(src_crs, dst_crs, always_xy=True)

        results = []
        for feat in layer:
            geom = feat.GetGeometryRef()
            if geom is None:
                continue
            parts = [geom.GetGeometryRef(i) for i in range(geom.GetGeometryCount())] \
                if geom.GetGeometryCount() > 0 else [geom]
            for part in parts:
                pts = part.GetPoints() or []
                if len(pts) < 2:
                    continue
                xs = [p[0] for p in pts]
                ys = [p[1] for p in pts]
                if transformer is not None:
                    xs, ys = transformer.transform(xs, ys)
                elev_ft = round(float(feat.GetField("ELEV")) * z_factor, 4)
                results.append((elev_ft, list(zip(xs, ys))))
        return results
    finally:
        src_ds = None


def _trace_contour_lines(xs, ys, band, levels) -> list:
    """Returns [(level, Nx2 array), ...] using contourpy, else a pyplot-free matplotlib Figure."""
    out = []
    if HAS_CONTOURPY:
        gen = contourpy.contour_generator(
            x=xs, y=ys, z=np.ma.masked_invalid(band), line_type=contourpy.LineType.Separate
        )
        for lvl in levels:
            for seg in gen.lines(float(lvl)):
                if len(seg) >= 2:
                    out.append((float(lvl), seg))
        return out

    fig = Figure()
    FigureCanvasAgg(fig)
    ax = fig.add_subplot(111)
    cs = ax.contour(xs, ys, band, levels=levels)
    if hasattr(cs, "allsegs"):
        for lvl_idx, elev_val in enumerate(cs.levels):
            for seg in cs.allsegs[lvl_idx]:
                if len(seg) >= 2:
                    out.append((float(elev_val), seg))
    elif hasattr(cs, "collections"):
        for lvl_idx, col in enumerate(cs.collections):
            for path in col.get_paths():
                if len(path.vertices) >= 2:
                    out.append((float(cs.levels[lvl_idx]), path.vertices))
    fig.clear()
    return out


def compute_contour_polylines(
    dem_path: str,
    minor_interval: float = 2.0,
    target_epsg: str = "EPSG:2284",
    smooth_contours: bool = True,
    z_factor: float = 1.0
) -> list:
    """
    Thread-safe (no MicroStation calls). Traces contours from the DEM.
    z_factor converts the DEM's stored Z unit to ftUS so intervals/labels are always in feet.
    Returns [(elev_ft, [(x, y), ...]), ...] with XY in target_epsg units.
    """
    if not os.path.exists(dem_path) or minor_interval <= 0:
        return []

    polylines_with_elev = []

    # --- Tier 1: rasterio + contourpy / matplotlib ---
    if HAS_RASTERIO and HAS_NUMPY and (HAS_CONTOURPY or HAS_MATPLOTLIB):
        try:
            with rasterio.open(dem_path) as src:
                band = src.read(1).astype(np.float64)
                nodata = src.nodata
                transform = src.transform
                src_crs = src.crs

            nodata_mask = np.isnan(band)
            if nodata is not None:
                nodata_mask = nodata_mask | np.isclose(band, nodata)
            nodata_mask = nodata_mask | (band < -10000.0) | (band > 50000.0)
            if np.all(nodata_mask):
                return []

            if abs(z_factor - 1.0) > 1e-9:
                band = band * z_factor

            if smooth_contours:
                band = _smooth_dem_grid_numpy(band, nodata_mask, passes=2)
            else:
                band[nodata_mask] = np.nan

            z_min = float(np.nanmin(band))
            z_max = float(np.nanmax(band))
            if not np.isfinite(z_min) or not np.isfinite(z_max) or (z_max - z_min) < minor_interval:
                return []

            start_elev = math.ceil(z_min / minor_interval) * minor_interval
            end_elev = math.floor(z_max / minor_interval) * minor_interval
            levels = np.arange(start_elev, end_elev + (minor_interval * 0.5), minor_interval)
            if len(levels) == 0:
                return []

            rows, cols = band.shape
            xs = transform.c + (np.arange(cols) + 0.5) * transform.a
            ys = transform.f + (np.arange(rows) + 0.5) * transform.e

            coord_transformer = None
            if HAS_PYPROJ and src_crs is not None:
                dst_crs = CRS.from_user_input(target_epsg)
                if CRS.from_user_input(src_crs) != dst_crs:
                    coord_transformer = Transformer.from_crs(src_crs, dst_crs, always_xy=True)

            for elev_val, seg in _trace_contour_lines(xs, ys, band, levels):
                seg = np.asarray(seg, dtype=np.float64)
                if coord_transformer is not None:
                    tx, ty = coord_transformer.transform(seg[:, 0], seg[:, 1])
                    pts = [(float(a), float(b)) for a, b in zip(tx, ty)]
                else:
                    pts = [(float(p[0]), float(p[1])) for p in seg]
                polylines_with_elev.append((round(float(elev_val), 4), pts))
        except Exception as trace_ex:
            log_message("Contour engine fallback", str(trace_ex), OutputMessagePriority.eWarning)
            polylines_with_elev = []

    # --- Tier 2: osgeo.gdal.ContourGenerate ---
    if not polylines_with_elev and HAS_OSGEO_GDAL:
        try:
            polylines_with_elev = _contours_via_gdal(dem_path, minor_interval, target_epsg, z_factor)
        except Exception as gdal_ex:
            log_message("GDAL Contour Fallback", str(gdal_ex), OutputMessagePriority.eWarning)

    if not polylines_with_elev:
        log_message(
            "No contours generated",
            f"No contour engine produced output for {os.path.basename(dem_path)}.",
            OutputMessagePriority.eWarning
        )
    return polylines_with_elev


GROUND_CLASS = 2
NOISE_CLASSES = (7, 18)
MAX_GRID_CELLS = 6_000_000


def build_ground_grid_from_las(pc_files: list, bbox_wgs84: tuple, target_epsg: str,
                               cell_ft: float = 3.0, cancel_cb=None):
    """
    Bins LiDAR ground returns (class 2) into a mean-Z grid in target_epsg with Z in ftUS, so
    contours work without rasterio/GDAL (MicroStation's Python ships neither). Falls back to all
    non-noise returns when a tile is unclassified. Returns (xs, ys, grid, cell_ft) or None.
    """
    if not (HAS_LASPY and HAS_PYPROJ and HAS_NUMPY) or not pc_files or not bbox_wgs84:
        return None
    dst = CRS.from_user_input(target_epsg)
    x0, y0, x1, y1 = _bbox_in_crs(bbox_wgs84, dst)
    unit_ft = crs_meters_per_unit(dst) / US_SURVEY_FOOT_IN_METERS
    cell = max(cell_ft / unit_ft, math.sqrt(max((x1 - x0) * (y1 - y0), 1.0) / MAX_GRID_CELLS))
    nx = max(2, int(math.ceil((x1 - x0) / cell)))
    ny = max(2, int(math.ceil((y1 - y0) / cell)))
    n = nx * ny

    g_sum, g_cnt = np.zeros(n), np.zeros(n)
    a_sum, a_cnt = np.zeros(n), np.zeros(n)
    for fp in pc_files:
        job = _LasJob(fp, bbox_wgs84, target_epsg, True, True, True)
        for chunk, x, y, z in job.iter_chunks(cancel_cb):
            ix = ((x - x0) / cell).astype(np.int64)
            iy = ((y - y0) / cell).astype(np.int64)
            ok = (ix >= 0) & (ix < nx) & (iy >= 0) & (iy < ny)
            try:
                cls = np.asarray(chunk.classification)
            except Exception:
                cls = np.zeros(len(x), dtype=np.uint8)
            idx = iy * nx + ix
            ground = ok & (cls == GROUND_CLASS)
            other = ok & ~np.isin(cls, NOISE_CLASSES)
            g_sum += np.bincount(idx[ground], weights=z[ground], minlength=n)
            g_cnt += np.bincount(idx[ground], minlength=n)
            a_sum += np.bincount(idx[other], weights=z[other], minlength=n)
            a_cnt += np.bincount(idx[other], minlength=n)
        if cancel_cb is not None and cancel_cb():
            return None

    use_ground = g_cnt.sum() >= 1000
    s, c = (g_sum, g_cnt) if use_ground else (a_sum, a_cnt)
    if c.sum() == 0:
        return None
    with np.errstate(invalid="ignore", divide="ignore"):
        grid = np.where(c > 0, s / c, np.nan).reshape(ny, nx)

    # Fill small gaps (buildings/water/sparse cells) from neighbours; large voids stay empty.
    for _ in range(4):
        holes = np.isnan(grid)
        if not holes.any():
            break
        p = np.pad(grid, 1, mode="constant", constant_values=np.nan)
        neigh = np.stack([p[:-2, 1:-1], p[2:, 1:-1], p[1:-1, :-2], p[1:-1, 2:]])
        cnt = np.sum(~np.isnan(neigh), axis=0)
        with np.errstate(invalid="ignore"):
            mean = np.nansum(neigh, axis=0) / np.where(cnt > 0, cnt, 1)
        fill = holes & (cnt >= 2)
        grid[fill] = mean[fill]

    xs = x0 + (np.arange(nx) + 0.5) * cell
    ys = y0 + (np.arange(ny) + 0.5) * cell
    log_message("Ground surface built from LiDAR",
                f"{nx}x{ny} grid @ {cell * unit_ft:.1f} ft using "
                f"{'ground (class 2)' if use_ground else 'all non-noise'} returns.")
    return xs, ys, grid, cell * unit_ft


def classify_vdot_terrain_from_grid(grid: np.ndarray, cell_ft: float) -> tuple:
    """Same VDOT slope rules as classify_vdot_terrain_intervals_from_dem, on an in-memory ftUS grid."""
    try:
        gy, gx = np.gradient(grid, cell_ft, cell_ft)
        slopes = np.sqrt(gx ** 2 + gy ** 2) * 100.0
        slopes = slopes[~np.isnan(slopes)]
        if len(slopes) == 0:
            raise ValueError("no valid slopes")
        med = float(np.median(slopes))
    except Exception:
        return 2.0, 10.0, "Rolling Terrain (Default Fallback)", 5.0
    if med < 2.0:
        return 1.0, 5.0, f"VDOT Flat Terrain (Median Slope: {med:.1f}% < 2%)", med
    if med <= 10.0:
        return 2.0, 10.0, f"VDOT Rolling Terrain (Median Slope: {med:.1f}% [2%–10%])", med
    return 5.0, 10.0, f"VDOT Mountainous / Steep (Median Slope: {med:.1f}% > 10%)", med


def load_dem_grid_pil(dem_path: str, bbox_wgs84: tuple = None, z_factor: float = None):
    """
    Reads a single-band GeoTIFF with Pillow (MicroStation's Python has no rasterio/GDAL),
    cropped to bbox_wgs84. Returns (xs, ys, grid_ftUS, src_crs, cell_ft) or None.
    """
    try:
        from PIL import Image
    except ImportError:
        return None
    Image.MAX_IMAGE_PIXELS = None
    with Image.open(dem_path) as im:
        tags = im.tag_v2
        scale = tags.get(33550)
        tie = tags.get(33922)
        if not scale or not tie or len(tie) < 6:
            return None
        sx, sy = float(scale[0]), float(scale[1])
        keys = {}
        gk = tags.get(34735)
        if gk:
            for i in range(4, 4 + 4 * int(gk[3]), 4):
                if gk[i + 1] == 0:
                    keys[gk[i]] = gk[i + 3]
        epsg = keys.get(3072) or keys.get(2048)
        src_crs = CRS.from_epsg(int(epsg)) if epsg and int(epsg) != 32767 else None
        # Origin of pixel (0,0)'s outer corner; PixelIsPoint rasters tie to pixel centres.
        ox = float(tie[3]) - float(tie[0]) * sx
        oy = float(tie[4]) + float(tie[1]) * sy
        if keys.get(1025) == 2:
            ox -= 0.5 * sx
            oy += 0.5 * sy
        w, h = im.size
        c0, r0, c1, r1 = 0, 0, w, h
        if bbox_wgs84 and src_crs is not None:
            bx0, by0, bx1, by1 = _bbox_in_crs(bbox_wgs84, src_crs)
            c0 = max(0, int(math.floor((bx0 - ox) / sx)) - 2)
            c1 = min(w, int(math.ceil((bx1 - ox) / sx)) + 2)
            r0 = max(0, int(math.floor((oy - by1) / sy)) - 2)
            r1 = min(h, int(math.ceil((oy - by0) / sy)) + 2)
            if c1 - c0 < 2 or r1 - r0 < 2:
                return None
        band = np.asarray(im.crop((c0, r0, c1, r1)), dtype=np.float64)
        nodata = tags.get(42113)

    mask = ~np.isfinite(band) | (band < -10000.0) | (band > 50000.0)
    if nodata is not None:
        try:
            mask |= np.isclose(band, float(str(nodata).strip("\x00 ")))
        except ValueError:
            pass
    if np.all(mask):
        return None
    if z_factor is None:
        vunit = keys.get(4099)
        z_factor = (z_to_ftus_factor(src_crs) if vunit is None
                    else (1.0 if vunit == 9003 else 0.3048 / US_SURVEY_FOOT_IN_METERS if vunit == 9002
                          else METERS_TO_US_SURVEY_FEET))
    band = band * z_factor
    band[mask] = np.nan
    xs = ox + (np.arange(c0, c1) + 0.5) * sx
    ys = oy - (np.arange(r0, r1) + 0.5) * sy
    cell_ft = sx * crs_meters_per_unit(src_crs) / US_SURVEY_FOOT_IN_METERS
    return xs, ys, band, src_crs, cell_ft


def compute_contour_polylines_from_grid(xs, ys, grid: np.ndarray, minor_interval: float,
                                        smooth_contours: bool = True, src_crs=None,
                                        target_epsg: str = None) -> list:
    """Traces contours from an in-memory ftUS grid; XY is reprojected to target_epsg if src_crs differs."""
    if not (HAS_CONTOURPY or HAS_MATPLOTLIB) or minor_interval <= 0:
        return []
    band = grid.astype(np.float64).copy()
    nodata_mask = np.isnan(band)
    if np.all(nodata_mask):
        return []
    if smooth_contours:
        # Raw LiDAR ground grids are noisier than delivered DEMs, so smooth harder.
        band = _smooth_dem_grid_numpy(band, nodata_mask, passes=4)
    cell = abs(float(xs[1] - xs[0])) if len(xs) > 1 else 1.0
    min_len = 10.0 * cell
    z_min, z_max = float(np.nanmin(band)), float(np.nanmax(band))
    if (z_max - z_min) < minor_interval:
        return []
    levels = np.arange(math.ceil(z_min / minor_interval) * minor_interval,
                       math.floor(z_max / minor_interval) * minor_interval + minor_interval * 0.5,
                       minor_interval)
    to_dst = None
    if src_crs is not None and target_epsg and HAS_PYPROJ:
        dst_crs = CRS.from_user_input(target_epsg)
        if CRS.from_user_input(src_crs) != dst_crs:
            to_dst = Transformer.from_crs(src_crs, dst_crs, always_xy=True)
    out = []
    for elev_val, seg in _trace_contour_lines(xs, ys, band, levels):
        seg = np.asarray(seg, dtype=np.float64)
        if float(np.sum(np.hypot(*np.diff(seg, axis=0).T))) < min_len:
            continue
        if to_dst is not None:
            tx, ty = to_dst.transform(seg[:, 0], seg[:, 1])
            seg = np.column_stack([tx, ty])
        out.append((round(float(elev_val), 4), [(float(p[0]), float(p[1])) for p in seg]))
    return out


def _add_linestring_to_model(pts_uor, level_id: int, dgn_model, color: int = None, weight: int = None,
                             style: int = None) -> bool:
    is_3d = dgn_model.Is3d()
    eeh = EditElementHandle()
    created = False
    try:
        cv = CurveVector.CreateLinear(pts_uor, CurveVector.eBOUNDARY_TYPE_Open, False)
        if cv is not None:
            created = (DraftingElementSchema.ToElement(eeh, cv, None, is_3d, dgn_model) == BentleyStatus.eSUCCESS)
    except Exception:
        pass
    if not created and "LineStringHandler" in globals():
        try:
            created = (LineStringHandler.CreateLineStringElement(eeh, None, pts_uor, is_3d, dgn_model)
                       == BentleyStatus.eSUCCESS)
        except Exception:
            pass
    if not created:
        return False
    prop_setter = ElementPropertiesSetter()
    prop_setter.SetLevel(level_id)
    if color is not None:
        prop_setter.SetColor(int(color))
    if weight is not None:
        prop_setter.SetWeight(int(weight))
    if style is not None:
        try:
            prop_setter.SetLinestyle(int(style), None)
        except Exception:
            pass
    prop_setter.Apply(eeh)
    return eeh.AddToModel() == BentleyStatus.eSUCCESS


def list_line_style_names(dgn_file=None) -> list:
    """Standard styles 0-7 followed by the named line styles available to the active DGN."""
    names = [str(i) for i in range(8)]
    seen = set(names)
    try:
        if dgn_file is None:
            _, dgn_file, _ = get_active_model_and_uor()
        ls_map = LineStyleManager.GetLineStyleMap(dgn_file) if dgn_file is not None else None
        extra = []
        for entry in (ls_map or []):
            try:
                nm = str(entry.GetStyleName()).strip()
            except Exception:
                continue
            if nm and nm.lower() not in seen:
                seen.add(nm.lower())
                extra.append(nm)
        names.extend(sorted(extra, key=str.lower))
    except Exception:
        pass
    return names


def resolve_line_style_id(name, dgn_file) -> int:
    """Line style name or number -> style id; unknown names fall back to 0 (solid)."""
    text = str(name if name is not None else "").strip()
    if not text:
        return 0
    if text.isdigit() and 0 <= int(text) <= 7:
        return int(text)
    try:
        style_id = int(LineStyleManager.GetNumberFromName(text, dgn_file, True))
        # 0 means "not found" for a named style; BYLEVEL / BYCELL are not real styles.
        if style_id not in (0, STYLE_BYLEVEL, STYLE_BYCELL):
            return style_id
    except Exception:
        pass
    log_message("Contour line style", f"Line style '{text}' was not found; using 0 (solid).",
                OutputMessagePriority.eWarning)
    return 0


def _sym_int(value, default: int, low: int, high: int) -> int:
    """Accepts 3, '3' or 'Red (3)'; out-of-range or unreadable values fall back to default."""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        num = int(value)
    else:
        m = re.search(r"(-?\d+)\s*\)?\s*$", str(value if value is not None else ""))
        num = int(m.group(1)) if m else None
    return num if num is not None and low <= num <= high else int(default)


def normalize_contour_symbology(symbology) -> dict:
    """Fills missing / invalid entries in a symbology dict with the GIS_USGS defaults."""
    out = default_contour_symbology()
    for key, row in (symbology or {}).items():
        if key not in out or not isinstance(row, dict):
            continue
        d = out[key]
        lvl = str(row.get("level") or "").strip()
        if lvl:
            d["level"] = lvl
        d["color"] = _sym_int(row.get("color"), d["color"], 0, 254)
        d["weight"] = _sym_int(row.get("weight"), d["weight"], 0, 31)
        ls = str(row.get("style") if row.get("style") is not None else "").strip()
        if ls:
            d["style"] = ls
    return out


def contour_level_names(symbology=None) -> tuple:
    """Every level this tool writes contours to (current symbology + legacy names), de-duplicated."""
    sym = normalize_contour_symbology(symbology)
    names = []
    for nm in [sym[k]["level"] for k, *_ in CONTOUR_SYMBOLOGY_ROWS] + list(LEGACY_CONTOUR_LEVEL_NAMES):
        if nm.lower() not in [n.lower() for n in names]:
            names.append(nm)
    return tuple(names)


def remove_previous_contours_from_dgn(symbology=None) -> int:
    """Deletes every element on this tool's contour/label levels in the active model. Returns the count."""
    return remove_elements_on_levels(contour_level_names(symbology))


def remove_elements_on_levels(level_names) -> int:
    """Deletes every graphic element on the named levels in the active model. Returns the count."""
    dgn_model, dgn_file, _ = get_active_model_and_uor()
    if dgn_model is None or dgn_file is None:
        return 0
    level_cache = dgn_file.GetLevelCache()
    level_ids = set()
    for name in level_names:
        try:
            handle = _call_str(level_cache.GetLevelByName, name)
            if handle.IsValid():
                level_ids.add(int(handle.GetLevelId()))
        except Exception:
            continue
    if not level_ids:
        return 0

    # Collect first, then delete, so the model's element list is not modified while iterating.
    targets = []
    for elem_ref in list(dgn_model.GetGraphicElements() or []):
        try:
            if int(ElementHandle(elem_ref).GetElement().ehdr.level) in level_ids:
                targets.append(elem_ref)
        except Exception:
            continue

    removed = 0
    for elem_ref in targets:
        try:
            if EditElementHandle(elem_ref, dgn_model).DeleteFromModel() == BentleyStatus.eSUCCESS:
                removed += 1
        except Exception:
            continue
    return removed


def write_contours_into_dgn(
    polylines_with_elev: list,
    minor_interval: float = 2.0,
    major_interval: float = 10.0,
    target_epsg: str = "EPSG:2284",
    label_major_contours: bool = True,
    label_spacing_ft: float = 500.0,
    text_height_ft: float = 2.5,
    mask_and_break_lines: bool = True,
    halo_padding_ft: float = 1.5,
    symbology: dict = None,
    label_minor_contours: bool = False
) -> tuple:
    """
    Main-thread only. Writes Major/Minor contours, broken lines, halos and labels into the DGN.
    `symbology` is {row_key: {"level", "color", "style", "weight"}} for the major_line, major_text,
    minor_line and minor_text rows (missing / invalid values use the GIS_USGS defaults).
    Geometry is converted into the DGN GCS (when different) and into US Survey Feet, then
    placed using the model's real UOR-per-foot (works for metric or imperial working units).
    Returns (major_elements_count, minor_elements_count, labels_placed_count).
    """
    if not polylines_with_elev or minor_interval <= 0:
        return 0, 0, 0

    if major_interval < minor_interval:
        major_interval = minor_interval * 5.0
    elif abs(major_interval / minor_interval - round(major_interval / minor_interval)) > 1e-6:
        log_message(
            "Contour interval warning",
            f"Major ({major_interval:g}) is not a multiple of Minor ({minor_interval:g}); "
            "some major contours will be missing.",
            OutputMessagePriority.eWarning
        )

    dgn_model, dgn_file, _ = get_active_model_and_uor()
    if dgn_model is None:
        return 0, 0, 0

    ctx = get_placement_context(target_epsg)
    if ctx["note"]:
        log_message("Contour placement", ctx["note"])
    uor_per_ft = ctx["uor_per_ft"]
    origin = ctx["origin"]

    sym = normalize_contour_symbology(symbology)
    lvl_ids, styles = {}, {}
    for key, *_ in CONTOUR_SYMBOLOGY_ROWS:
        row = sym[key]
        styles[key] = resolve_line_style_id(row["style"], dgn_file)
        lvl_ids[key] = ensure_level_exists(dgn_file, dgn_model, row["level"],
                                           color_idx=row["color"], weight=row["weight"])
        log_message("Contour level", f"{row['level']}  color {row['color']}  style {row['style']}  "
                                     f"weight {row['weight']}")

    major_polylines, minor_polylines = [], []
    for elev, coords in polylines_with_elev:
        if len(coords) < 2:
            continue
        coords_ft = target_coords_to_ft(coords, ctx)
        rem = abs(elev % major_interval)
        if (rem < 1e-3) or (abs(rem - major_interval) < 1e-3):
            major_polylines.append((elev, coords_ft))
        else:
            minor_polylines.append((elev, coords_ft))

    counts = []
    labels_placed = 0
    for polys, line_key, text_key, do_labels in (
        (major_polylines, "major_line", "major_text", label_major_contours),
        (minor_polylines, "minor_line", "minor_text", label_minor_contours),
    ):
        n_lines, n_labels = process_major_contour_labeling_and_breaking(
            major_polylines=polys,
            label_spacing_ft=label_spacing_ft,
            text_height_ft=text_height_ft,
            halo_padding_ft=halo_padding_ft,
            mask_and_break_lines=mask_and_break_lines,
            major_lvl_id=lvl_ids[line_key],
            text_lvl_id=lvl_ids[text_key],
            mask_lvl_id=lvl_ids[text_key],
            dgn_model=dgn_model,
            dgn_file=dgn_file,
            uor_per_ft=uor_per_ft,
            label_major_contours=do_labels,
            origin=origin,
            major_color=sym[line_key]["color"],
            line_weight=sym[line_key]["weight"],
            line_style=styles[line_key],
            text_color=sym[text_key]["color"],
            text_weight=sym[text_key]["weight"],
        )
        counts.append(n_lines)
        labels_placed += n_labels
    major_elem_count, minor_count = counts

    log_message(
        "Generated VDOT Contours & Masked Labels",
        f"Major Segments: {major_elem_count} | Minor: {minor_count} | Labels: {labels_placed}"
    )
    return major_elem_count, minor_count, labels_placed


def generate_contours_from_dem_into_dgn(
    dem_path: str,
    minor_interval: float = 2.0,
    major_interval: float = 10.0,
    target_epsg: str = "EPSG:2284",
    smooth_contours: bool = True,
    label_major_contours: bool = True,
    label_spacing_ft: float = 500.0,
    text_height_ft: float = 2.5,
    mask_and_break_lines: bool = True,
    halo_padding_ft: float = 1.5,
    z_factor: float = 1.0,
    symbology: dict = None,
    label_minor_contours: bool = False
) -> tuple:
    """Convenience wrapper (main thread): compute + write in one call."""
    polylines = compute_contour_polylines(dem_path, minor_interval, target_epsg, smooth_contours, z_factor)
    return write_contours_into_dgn(
        polylines, minor_interval, major_interval, target_epsg, label_major_contours,
        label_spacing_ft, text_height_ft, mask_and_break_lines, halo_padding_ft,
        symbology=symbology, label_minor_contours=label_minor_contours
    )


# ==============================================================================
# 3. POINT CLOUD (.LAZ / .LAS) DISK CROPPING, REPROJECTION & MULTI-TILE MERGING
# ==============================================================================

def _detect_las_crs(header, min_lon: float, max_lon: float, fallback_epsg: str):
    try:
        parsed_crs = header.parse_crs()
        if parsed_crs is not None:
            return CRS.from_user_input(parsed_crs)
    except Exception:
        pass

    sample_x = float(header.mins[0])
    if 200000.0 <= sample_x <= 900000.0:
        center_lon = (min_lon + max_lon) * 0.5
        return CRS.from_epsg(26917 if center_lon < -78.0 else 26918)
    return CRS.from_user_input(fallback_epsg)


def _bbox_in_crs(bbox_wgs84: tuple, crs) -> tuple:
    min_lon, min_lat, max_lon, max_lat = bbox_wgs84
    to_src = Transformer.from_crs("EPSG:4326", crs, always_xy=True)
    xs, ys = to_src.transform([min_lon, max_lon, min_lon, max_lon], [min_lat, max_lat, max_lat, min_lat])
    return min(xs), min(ys), max(xs), max(ys)


def _build_rescaled_record(sub_points, header, out_x, out_y, out_z):
    """
    Builds a point record bound to `header`'s scales/offsets.
    Assigning the source record directly kept the ORIGINAL file's scale/offset in the raw
    integers while the writer's header advertised new ones, producing corrupted coordinates.
    """
    rec = laspy.ScaleAwarePointRecord.zeros(len(out_x), header=header)
    src_dims = set(sub_points.point_format.dimension_names)
    for dim in header.point_format.dimension_names:
        if dim in ("X", "Y", "Z") or dim not in src_dims:
            continue
        try:
            rec[dim] = sub_points[dim]
        except Exception:
            pass
    rec.x = out_x
    rec.y = out_y
    rec.z = out_z
    return rec


def _las_output_ext() -> str:
    try:
        if laspy.LazBackend.detect_available():
            return ".laz"
    except Exception:
        pass
    return ".las"


class _LasJob:
    """Per-source-file plan: CRS, crop window, transform and Z factor (computed from the header only)."""

    def __init__(self, fp, bbox_wgs84, target_epsg, crop, reproject, convert_z, ground_only=False):
        with laspy.open(fp) as reader:
            self.header = reader.header
        self.path = fp
        self.ground_only = ground_only
        min_lon, _, max_lon, _ = bbox_wgs84
        self.src_crs = _detect_las_crs(self.header, min_lon, max_lon, target_epsg)
        self.dst_crs = CRS.from_user_input(target_epsg) if reproject else self.src_crs
        self.to_dst = (Transformer.from_crs(self.src_crs, self.dst_crs, always_xy=True)
                       if self.src_crs != self.dst_crs else None)
        self.z_factor = z_to_ftus_factor(self.src_crs) if convert_z else 1.0
        self.crop_box = _bbox_in_crs(bbox_wgs84, self.src_crs) if crop else None

    @property
    def is_noop(self) -> bool:
        return (self.crop_box is None and self.to_dst is None and not self.ground_only
                and abs(self.z_factor - 1.0) < 1e-9)

    def dst_bounds(self) -> tuple:
        """Approximate output (min_x, min_y, min_z) used for header offsets."""
        if self.crop_box is not None:
            x0, y0, x1, y1 = self.crop_box
        else:
            x0, y0, x1, y1 = self.header.mins[0], self.header.mins[1], self.header.maxs[0], self.header.maxs[1]
        xs, ys = [x0, x1, x0, x1], [y0, y1, y1, y0]
        if self.to_dst is not None:
            xs, ys = self.to_dst.transform(xs, ys)
        return min(xs), min(ys), float(self.header.mins[2]) * self.z_factor

    def iter_chunks(self, cancel_cb=None):
        """Yields (sub_points, x, y, z) per chunk, streaming instead of loading whole tiles."""
        with laspy.open(self.path) as reader:
            for chunk in reader.chunk_iterator(LAS_CHUNK_POINTS):
                if cancel_cb is not None and cancel_cb():
                    return
                x = np.asarray(chunk.x, dtype=np.float64)
                y = np.asarray(chunk.y, dtype=np.float64)
                z = np.asarray(chunk.z, dtype=np.float64)
                if self.crop_box is not None:
                    cx0, cy0, cx1, cy1 = self.crop_box
                    mask = (x >= cx0) & (x <= cx1) & (y >= cy0) & (y <= cy1)
                    if not mask.any():
                        continue
                    chunk, x, y, z = chunk[mask], x[mask], y[mask], z[mask]
                if self.ground_only:
                    mask = np.asarray(chunk.classification) == GROUND_CLASS
                    if not mask.any():
                        continue
                    chunk, x, y, z = chunk[mask], x[mask], y[mask], z[mask]
                if self.to_dst is not None:
                    x, y = self.to_dst.transform(x, y)
                    x, y = np.asarray(x), np.asarray(y)
                if abs(self.z_factor - 1.0) > 1e-9:
                    z = z * self.z_factor
                yield chunk, x, y, z


def _add_wkt1_crs(hdr, crs):
    """MicroStation's POD converter can't parse WKT2 (laspy's default) and fails the convert,
    so write the CRS as WKT1 (GDAL flavour), the same form USGS/GeoCue tiles use."""
    from pyproj.enums import WktVersion
    from laspy.vlrs.known import WktCoordinateSystemVlr
    wkt = CRS.from_user_input(crs).to_wkt(WktVersion.WKT1_GDAL)
    hdr.vlrs.append(WktCoordinateSystemVlr(wkt))
    hdr.global_encoding.wkt = True


def _stream_jobs_to_file(jobs: list, out_path: str, cancel_cb=None) -> int:
    """Streams one or more _LasJob sources into a single output file. Returns points written."""
    first = jobs[0]
    hdr = laspy.LasHeader(point_format=first.header.point_format, version=first.header.version)
    hdr.scales = np.array([0.001, 0.001, 0.001])
    bounds = [j.dst_bounds() for j in jobs]
    hdr.offsets = np.array([
        math.floor(min(b[0] for b in bounds)),
        math.floor(min(b[1] for b in bounds)),
        math.floor(min(b[2] for b in bounds)),
    ])
    try:
        _add_wkt1_crs(hdr, first.dst_crs)
    except Exception:
        try:
            hdr.add_crs(first.dst_crs)
        except Exception:
            pass
    try:
        hdr.global_encoding.gps_time_type = first.header.global_encoding.gps_time_type
    except Exception:
        pass

    written = 0
    try:
        with laspy.open(out_path, mode="w", header=hdr) as writer:
            for job in jobs:
                for sub_pts, ox, oy, oz in job.iter_chunks(cancel_cb):
                    writer.write_points(_build_rescaled_record(sub_pts, hdr, ox, oy, oz))
                    written += len(ox)
    except Exception:
        if os.path.exists(out_path):
            try:
                os.remove(out_path)
            except OSError:
                pass
        raise
    if written == 0 and os.path.exists(out_path):
        try:
            os.remove(out_path)
        except OSError:
            pass
    return written


def _pdal_z_factor(fp: str) -> float:
    """Detects the vertical unit via `pdal info --summary` and returns the ftUS multiplier."""
    try:
        res = subprocess.run(
            ["pdal", "info", "--summary", fp], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            check=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)
        )
        srs = json.loads(res.stdout.decode("utf-8", "replace")).get("summary", {}).get("srs", {})
        wkt = srs.get("compoundwkt") or srs.get("wkt") or srs.get("horizontal")
        if wkt:
            return z_to_ftus_factor(wkt)
    except Exception:
        pass
    return METERS_TO_US_SURVEY_FEET


def _pdal_branch(fp: str, idx: int, bbox_wgs84, target_epsg, crop, reproject, convert_z,
                 ground_only=False) -> tuple:
    """Per-file PDAL stages (each file gets its own Z factor). Returns (stages, last_tag)."""
    min_lon, min_lat, max_lon, max_lat = bbox_wgs84
    tag = f"r{idx}"
    stages = [{"type": "readers.las", "filename": fp, "tag": tag}]
    if ground_only:
        stages.append({"type": "filters.range", "inputs": [tag], "tag": f"g{idx}",
                       "limits": f"Classification[{GROUND_CLASS}:{GROUND_CLASS}]"})
        tag = f"g{idx}"
    if crop:
        stages.append({"type": "filters.crop", "inputs": [tag], "tag": f"c{idx}", "a_srs": "EPSG:4326",
                       "bounds": f"([{min_lon}, {max_lon}], [{min_lat}, {max_lat}])"})
        tag = f"c{idx}"
    if reproject and target_epsg:
        stages.append({"type": "filters.reprojection", "inputs": [tag], "tag": f"p{idx}", "out_srs": target_epsg})
        tag = f"p{idx}"
    if convert_z:
        factor = _pdal_z_factor(fp)
        if abs(factor - 1.0) > 1e-9:
            stages.append({"type": "filters.assign", "inputs": [tag], "tag": f"z{idx}",
                           "value": f"Z = Z * {factor!r}"})
            tag = f"z{idx}"
    return stages, tag


def _run_pdal(stages: list, out_path: str) -> bool:
    subprocess.run(
        ["pdal", "pipeline", "--stdin"],
        input=json.dumps({"pipeline": stages}).encode("utf-8"),
        check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)
    )
    return os.path.exists(out_path) and os.path.getsize(out_path) > 0


def process_and_merge_pointclouds_on_disk(
    pc_files: list,
    bbox_wgs84: tuple,
    target_epsg: str = "EPSG:2284",
    crop_on_disk: bool = True,
    merge_into_one: bool = True,
    reproject_to_state_plane: bool = True,
    convert_z_to_feet: bool = True,
    output_dir: str = "",
    cancel_cb=None,
    ground_only: bool = False
) -> list:
    """
    Crops / reprojects / converts Z / merges LAS-LAZ tiles; ground_only keeps Class 2 returns only. laspy streams in chunks of
    LAS_CHUNK_POINTS so multi-GB tiles no longer need to fit in RAM; PDAL CLI is the fallback.
    Z conversion detects the source vertical unit (feet sources are no longer multiplied again).
    """
    if not pc_files:
        return []

    pod_files = [f for f in pc_files if os.path.splitext(f)[1].lower() == ".pod"]
    las_laz_files = [f for f in pc_files if os.path.splitext(f)[1].lower() in (".laz", ".las")]
    do_merge = merge_into_one and len(las_laz_files) > 1

    if not las_laz_files or not (crop_on_disk or do_merge or reproject_to_state_plane or convert_z_to_feet
                                 or ground_only):
        return pc_files

    epsg_clean = target_epsg.replace(":", "") if reproject_to_state_plane else "Native"
    crop_tag = ("Cropped_" if crop_on_disk else "") + ("Ground_" if ground_only else "")
    out_folder = output_dir or os.path.dirname(las_laz_files[0])

    if HAS_LASPY and HAS_NUMPY and HAS_PYPROJ:
        try:
            ext = _las_output_ext()
            if ext == ".las":
                log_message("No LAZ backend", "Writing uncompressed .las (pip install 'laspy[lazrs]')",
                            OutputMessagePriority.eWarning)
            jobs = [_LasJob(fp, bbox_wgs84, target_epsg, crop_on_disk, reproject_to_state_plane, convert_z_to_feet,
                            ground_only)
                    for fp in las_laz_files]

            if do_merge:
                out_path = os.path.join(out_folder, f"VA_LiDAR_Merged_{crop_tag}{epsg_clean}{ext}")
                written = _stream_jobs_to_file(jobs, out_path, cancel_cb)
                if written == 0:
                    log_message("Point cloud merge", "No points fell inside the selection.", OutputMessagePriority.eWarning)
                    return pc_files
                log_message("Merged Point Clouds (laspy)",
                            f"{os.path.basename(out_path)} ({written:,} points from {len(jobs)} tiles)")
                return [out_path] + pod_files

            processed = []
            for job in jobs:
                if cancel_cb is not None and cancel_cb():
                    break
                if job.is_noop:
                    processed.append(job.path)
                    continue
                base = os.path.splitext(job.path)[0]
                out_path = f"{base}_{crop_tag}{epsg_clean}{ext}"
                written = _stream_jobs_to_file([job], out_path, cancel_cb)
                if written == 0:
                    why = "no ground (Class 2) points" if ground_only else "no points"
                    log_message("Point cloud skipped", f"{os.path.basename(job.path)}: {why} inside selection",
                                OutputMessagePriority.eWarning)
                    continue
                log_message("Processed Point Cloud (laspy)", f"{os.path.basename(out_path)} ({written:,} points)")
                processed.append(out_path)
            return processed + pod_files

        except Exception as las_ex:
            log_message("laspy Processing Fallback", str(las_ex), OutputMessagePriority.eWarning)

    if HAS_PDAL_CLI:
        try:
            if do_merge:
                out_path = os.path.join(out_folder, f"VA_LiDAR_Merged_{crop_tag}{epsg_clean}.laz")
                stages, tags = [], []
                for i, fp in enumerate(las_laz_files):
                    branch, tag = _pdal_branch(fp, i, bbox_wgs84, target_epsg, crop_on_disk,
                                               reproject_to_state_plane, convert_z_to_feet, ground_only)
                    stages += branch
                    tags.append(tag)
                stages.append({"type": "filters.merge", "inputs": tags, "tag": "merged"})
                stages.append({"type": "writers.las", "inputs": ["merged"], "filename": out_path,
                               "scale_x": 0.001, "scale_y": 0.001, "scale_z": 0.001,
                               "offset_x": "auto", "offset_y": "auto", "offset_z": "auto"})
                if _run_pdal(stages, out_path):
                    return [out_path] + pod_files
            else:
                processed = []
                for i, fp in enumerate(las_laz_files):
                    out_path = f"{os.path.splitext(fp)[0]}_{crop_tag}{epsg_clean}.laz"
                    branch, tag = _pdal_branch(fp, i, bbox_wgs84, target_epsg, crop_on_disk,
                                               reproject_to_state_plane, convert_z_to_feet, ground_only)
                    branch.append({"type": "writers.las", "inputs": [tag], "filename": out_path,
                                   "offset_x": "auto", "offset_y": "auto", "offset_z": "auto"})
                    processed.append(out_path if _run_pdal(branch, out_path) else fp)
                return processed + pod_files
        except Exception as pdal_ex:
            log_message("PDAL CLI Processing Warning", str(pdal_ex), OutputMessagePriority.eWarning)

    return pc_files


# ==============================================================================
# POINT CLOUD & DEM ATTACHMENT + FENCE CLIPPING FUNCTIONS
# ==============================================================================

def attach_point_cloud_to_dgn(file_path: str) -> bool:
    if not os.path.exists(file_path):
        return False

    dgn_model, dgn_file, _ = get_active_model_and_uor()
    if dgn_model is None:
        return False

    level_id = ensure_level_exists(dgn_file, dgn_model, POINTCLOUD_LEVEL_NAME, color_idx=3)
    ext = os.path.splitext(file_path)[1].lower()
    norm_path = os.path.normpath(file_path)

    if ext in (".laz", ".las"):
        candidate_pod = os.path.splitext(norm_path)[0] + ".pod"
        if (
            os.path.exists(candidate_pod) and
            os.path.getsize(candidate_pod) > 0 and
            os.path.getmtime(candidate_pod) >= os.path.getmtime(norm_path)
        ):
            norm_path = candidate_pod
            ext = ".pod"

    if ext == ".pod" and "PointCloudHandler" in globals() and "PointCloudProperties" in globals():
        try:
            moniker = _call_str(DgnDocumentMoniker.CreateFromFileName, norm_path, None)
            pc_props = PointCloudProperties.Create(moniker, dgn_model)
            if pc_props is not None:
                eeh = EditElementHandle()
                if PointCloudHandler.CreatePointCloudElement(eeh, dgn_model, pc_props) == BentleyStatus.eSUCCESS:
                    prop_setter = ElementPropertiesSetter()
                    prop_setter.SetLevel(level_id)
                    prop_setter.Apply(eeh)
                    if eeh.AddToModel() == BentleyStatus.eSUCCESS:
                        log_message("Attached POD (Native API)", norm_path)
                        return True
        except Exception as api_ex:
            log_message("Native POD API Fallback", f"Switching to key-in: {api_ex}", OutputMessagePriority.eWarning)

    if ext in (".laz", ".las"):
        # MicroStation only attaches POD; conversion is dialog-driven, so the caller queues it.
        return False

    try:
        PyCadInputQueue.SendKeyin(f'ACTIVE LEVEL "{POINTCLOUD_LEVEL_NAME}"')
        PyCadInputQueue.SendKeyin(f'POINTCLOUD ATTACH "{norm_path}"')
        PyCadInputQueue.PythonMainLoop()
        log_message("Point Cloud Attach Queued", norm_path)
        return True
    except Exception as ex:
        log_message("Point Cloud Attach Failed", f"{norm_path}: {str(ex)}", OutputMessagePriority.eError)
        return False


def needs_pod_conversion(file_path: str) -> bool:
    if os.path.splitext(file_path)[1].lower() not in (".las", ".laz"):
        return False
    pod = os.path.splitext(os.path.normpath(file_path))[0] + ".pod"
    return not (os.path.exists(pod) and os.path.getsize(pod) > 0
                and os.path.getmtime(pod) >= os.path.getmtime(file_path))


def launch_pod_convert_dialog(file_path: str) -> bool:
    """Opens MicroStation's LAS/LAZ -> POD Convert dialog (then attach) for the given file."""
    norm_path = os.path.normpath(file_path)
    stale_tmp = os.path.splitext(norm_path)[0] + ".pod_tmp"
    if os.path.exists(stale_tmp):
        try:
            os.remove(stale_tmp)
        except OSError:
            log_message("Stale POD temp file is locked",
                        f"Restart MicroStation and delete {stale_tmp}, or the conversion will fail.",
                        OutputMessagePriority.eWarning)
    try:
        QApplication.clipboard().setText(norm_path)
    except Exception:
        pass
    try:
        PyCadInputQueue.SendKeyin(f'ACTIVE LEVEL "{POINTCLOUD_LEVEL_NAME}"')
        PyCadInputQueue.SendKeyin(f'POINTCLOUD ATTACH "{norm_path}"')
        log_message(
            "POD conversion: choose settings and click OK",
            f"Save the POD next to the source as '{os.path.splitext(os.path.basename(norm_path))[0]}.pod' "
            f"so future runs attach it automatically. Path copied to clipboard: {norm_path}"
        )
        return True
    except Exception as ex:
        log_message("Could not open POD Convert dialog", f"{norm_path}: {ex}", OutputMessagePriority.eError)
        return False


def attach_raster_dem_to_dgn(file_path: str) -> bool:
    if not os.path.exists(file_path):
        return False

    dgn_model, dgn_file, _ = get_active_model_and_uor()
    if dgn_model is not None:
        ensure_level_exists(dgn_file, dgn_model, RASTER_DEM_LEVEL_NAME, color_idx=2)

    norm_path = os.path.normpath(file_path)
    try:
        PyCadInputQueue.SendKeyin(f'ACTIVE LEVEL "{RASTER_DEM_LEVEL_NAME}"')
        PyCadInputQueue.SendKeyin(f'RASTER ATTACH INTERACTIVE OFF "{norm_path}"')
        PyCadInputQueue.PythonMainLoop()
        log_message("DEM Raster Attached", norm_path)
        return True
    except Exception as ex:
        log_message("DEM Raster Attach Failed", f"{norm_path}: {str(ex)}", OutputMessagePriority.eError)
        return False


def build_fence_clip_polygon_and_shape(uor_bounds: tuple):
    low_uor, high_uor = uor_bounds
    dgn_model, dgn_file, _ = get_active_model_and_uor()

    clip_pts = DPoint3dArray()
    clip_pts.append(DPoint3d(low_uor.x, low_uor.y, 0.0))
    clip_pts.append(DPoint3d(high_uor.x, low_uor.y, 0.0))
    clip_pts.append(DPoint3d(high_uor.x, high_uor.y, 0.0))
    clip_pts.append(DPoint3d(low_uor.x, high_uor.y, 0.0))
    clip_pts.append(DPoint3d(low_uor.x, low_uor.y, 0.0))

    elem_id = 0
    if dgn_model is not None:
        clip_eeh = EditElementHandle()
        if ShapeHandler.CreateShapeElement(clip_eeh, None, clip_pts, dgn_model.Is3d(), dgn_model) == BentleyStatus.eSUCCESS:
            lvl_id = ensure_level_exists(dgn_file, dgn_model, FENCE_CLIP_LEVEL_NAME, color_idx=6)
            prop_setter = ElementPropertiesSetter()
            prop_setter.SetLevel(lvl_id)
            prop_setter.Apply(clip_eeh)
            if clip_eeh.AddToModel() == BentleyStatus.eSUCCESS:
                elem_id = clip_eeh.GetElementId()

    return clip_pts, elem_id


def get_point_cloud_element_ids(dgn_model=None) -> set:
    """IDs of point-cloud elements currently in the model (snapshot taken before attaching)."""
    ids = set()
    if dgn_model is None:
        dgn_model, _, _ = get_active_model_and_uor()
    if dgn_model is None:
        return ids
    pc_type = getattr(MSElementTypes, "ePOINT_CLOUD_ELM", None)
    try:
        for elem_ref in list(dgn_model.GetGraphicElements() or []):
            try:
                eh = ElementHandle(elem_ref)
                if pc_type is not None and eh.GetElementType() == pc_type:
                    ids.add(int(eh.GetElementId()))
            except Exception:
                continue
    except Exception:
        pass
    return ids


def clip_point_clouds_to_uor_box(uor_bounds: tuple, clip_pts: DPoint3dArray, skip_ids: set = None) -> int:
    """
    Applies a clip boundary to point clouds attached during this run only (`skip_ids` holds
    pre-existing point clouds). Uses PointCloudClipProperties.SetClipBoundary on the element's
    PointCloudProperties; no longer issues CHOOSE ALL key-ins that clipped every cloud in the file.
    """
    if not uor_bounds or len(uor_bounds) != 2:
        return 0
    dgn_model, _, _ = get_active_model_and_uor()
    if dgn_model is None:
        return 0
    if "PointCloudClipProperties" not in globals() or "PointCloudHandler" not in globals():
        log_message("Point cloud clip skipped", "PointCloud API not available in this MicroStation build.",
                    OutputMessagePriority.eWarning)
        return 0

    skip_ids = skip_ids or set()
    pc_type = getattr(MSElementTypes, "ePOINT_CLOUD_ELM", None)
    clipped = 0
    failures = []

    for elem_ref in list(dgn_model.GetGraphicElements() or []):
        try:
            eeh = EditElementHandle(elem_ref, dgn_model)
            if pc_type is None or eeh.GetElementType() != pc_type:
                continue
            if int(eeh.GetElementId()) in skip_ids:
                continue
            handler = eeh.GetHandler()
            if not hasattr(handler, "GetPointCloudProperties"):
                handler = PointCloudHandler.Instance if hasattr(PointCloudHandler, "Instance") else handler
            props = handler.GetPointCloudProperties(eeh)
            if props is None:
                continue
            PointCloudClipProperties.SetClipBoundary(props, clip_pts)
            if handler.SetPointCloudProperties(eeh, props) == BentleyStatus.eSUCCESS:
                if eeh.ReplaceInModel(elem_ref) == BentleyStatus.eSUCCESS:
                    clipped += 1
        except Exception as ex:
            failures.append(str(ex))

    if failures:
        log_message("Point cloud clip warning",
                    f"{len(failures)} point cloud(s) could not be clipped: {failures[0]}",
                    OutputMessagePriority.eWarning)
    return clipped


def clip_rasters_to_uor_box(uor_bounds: tuple, clip_pts: DPoint3dArray, clip_elem_id: int = 0) -> int:
    if not uor_bounds or len(uor_bounds) != 2:
        return 0

    low_uor, high_uor = uor_bounds
    dgn_model, _, _ = get_active_model_and_uor()
    if dgn_model is None:
        return 0

    clipped_rasters = 0

    # MSPy (2026) exposes no factory for RasterClip, so raster clipping uses the RASTER CLIP key-ins.
    try:
        mid_x = (low_uor.x + high_uor.x) * 0.5
        mid_y = (low_uor.y + high_uor.y) * 0.5
        edge_pt = DPoint3d(low_uor.x, low_uor.y, 0.0)
        center_pt = DPoint3d(mid_x, mid_y, 0.0)

        fence_mgr = FenceManager.GetManager()
        if fence_mgr is not None and fence_mgr.IsFenceActive():
            PyCadInputQueue.SendKeyin('RASTER SELECT ALL')
            PyCadInputQueue.SendKeyin('RASTER CLIP BOUNDARY FENCE')
            PyCadInputQueue.SendDataPoint(center_pt, 1)
            PyCadInputQueue.SendKeyin('RASTER DESELECT ALL')
            PyCadInputQueue.PythonMainLoop()
            return 1
        elif clip_elem_id != 0:
            PyCadInputQueue.SendKeyin('RASTER SELECT ALL')
            PyCadInputQueue.SendKeyin('RASTER CLIP BOUNDARY ELEMENT')
            PyCadInputQueue.SendDataPoint(edge_pt, 1)
            PyCadInputQueue.SendDataPoint(center_pt, 1)
            PyCadInputQueue.SendKeyin('RASTER DESELECT ALL')
            PyCadInputQueue.PythonMainLoop()
            return 1
    except Exception:
        pass

    return 0


# ==============================================================================
# API QUERY FUNCTIONS: USGS 3DEP & VGIN
# ==============================================================================

def query_usgs_3dep(bbox_wgs84, dataset_label: str, max_items: int = 1000) -> list:
    min_lon, min_lat, max_lon, max_lat = bbox_wgs84
    dataset_name = USGS_DATASETS.get(dataset_label, "Lidar Point Cloud (LPC)")

    # TNM caps each page; previously only the first 100 tiles were returned for large AOIs.
    page_size = 100
    all_items = []
    offset = 0
    while offset < max_items:
        params = {
            "datasets": dataset_name,
            "bbox": f"{min_lon:.6f},{min_lat:.6f},{max_lon:.6f},{max_lat:.6f}",
            "outputFormat": "JSON",
            "max": min(page_size, max_items - offset),
            "offset": offset
        }
        url = f"{USGS_TNM_API_URL}?{urllib.parse.urlencode(params)}"
        req = urllib.request.Request(url, headers={"User-Agent": "MicroStation-MSPy-LiDAR-Client/1.0"})
        with urllib.request.urlopen(req, timeout=25) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        page = data.get("items", [])
        all_items.extend(page)
        total = int(data.get("total", 0) or 0)
        offset += page_size
        if not page or offset >= total:
            break

    results = []
    for item in all_items:
        dl_url = item.get("downloadURL")
        if not dl_url:
            continue

        b = item.get("boundingBox", {})
        item_bbox = None
        if all(k in b for k in ("minX", "minY", "maxX", "maxY")):
            item_bbox = (float(b["minX"]), float(b["minY"]), float(b["maxX"]), float(b["maxY"]))

        size_bytes = item.get("sizeInBytes") or 0
        size_mb = f"{size_bytes / (1024 * 1024):.1f} MB" if size_bytes else "Unknown"

        results.append({
            "source": "USGS 3DEP",
            "title": item.get("title", "USGS_Tile"),
            "date": item.get("publicationDate", "N/A"),
            "format": item.get("format", "LAZ/TIF"),
            "size": size_mb,
            "url": dl_url,
            "bbox": item_bbox
        })

    return results


_HREF_RE = re.compile(r'href\s*=\s*["\']([^"\']+)["\']', re.IGNORECASE)


def _extract_href(value) -> str:
    """VGIN download fields hold HTML anchors (<a href="...">Download LPC</a>); return the URL."""
    if not value:
        return ""
    text = str(value).strip()
    m = _HREF_RE.search(text)
    if m:
        return m.group(1).strip()
    return text if text.lower().startswith(("http://", "https://", "ftp://")) else ""


def vgin_layer_url(rest_url: str, layer_id: int) -> str:
    """Swap the layer number in a VGIN MapServer '/<n>/query' URL (falls back to the default service)."""
    url = (rest_url or VGIN_LIDAR_REST_URL).strip()
    m = re.search(r"/MapServer/\d+(/query)?/?$", url, re.IGNORECASE)
    if not m:
        url = VGIN_LIDAR_REST_URL
        m = re.search(r"/MapServer/\d+(/query)?/?$", url, re.IGNORECASE)
    return url[:m.start()] + f"/MapServer/{int(layer_id)}/query"


def _vgin_query_features(query_url: str, bbox_wgs84, return_geometry: bool = True, max_items: int = 5000) -> list:
    """Paged envelope-intersect query against one VGIN ArcGIS layer; returns the raw features."""
    min_lon, min_lat, max_lon, max_lat = bbox_wgs84
    features_out = []
    offset = 0
    page_size = 1000
    while len(features_out) < max_items:
        params = {
            "geometry": f"{min_lon:.6f},{min_lat:.6f},{max_lon:.6f},{max_lat:.6f}",
            "geometryType": "esriGeometryEnvelope",
            "inSR": "4326",
            "spatialRel": "esriSpatialRelIntersects",
            "outFields": "*",
            "returnGeometry": "true" if return_geometry else "false",
            "outSR": "4326",
            "resultOffset": str(offset),
            "resultRecordCount": str(page_size),
            "f": "json"
        }
        if not return_geometry:
            # VGIN layer 0 returns HTTP 500 for paged attribute-only queries; these result sets are tiny.
            for k in ("outSR", "resultOffset", "resultRecordCount"):
                params.pop(k, None)
        data = None
        last_err = None
        # The VGIN server intermittently returns HTTP 500; retry, and drop paging params on the first page.
        for attempt in range(3):
            try_params = dict(params)
            if attempt == 2 and offset == 0:
                try_params.pop("resultOffset", None)
                try_params.pop("resultRecordCount", None)
            url = f"{query_url}?{urllib.parse.urlencode(try_params)}"
            req = urllib.request.Request(url, headers={"User-Agent": "MicroStation-MSPy-LiDAR-Client/1.0"})
            try:
                with urllib.request.urlopen(req, timeout=30) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                if "error" in data and attempt < 2:
                    last_err = RuntimeError(f"VGIN REST Error: {data['error'].get('message', 'Unknown Error')}")
                    time.sleep(0.6 * (attempt + 1))
                    continue
                break
            except (urllib.error.HTTPError, urllib.error.URLError, OSError, ValueError) as ex:
                last_err = ex
                time.sleep(0.6 * (attempt + 1))
        if data is None:
            raise last_err or RuntimeError("VGIN REST query failed")

        if "error" in data:
            raise RuntimeError(f"VGIN REST Error: {data['error'].get('message', 'Unknown Error')}")

        features = data.get("features", []) or []
        features_out.extend(features)
        if not features or not data.get("exceededTransferLimit") or not return_geometry:
            break
        offset += len(features)
    return features_out[:max_items]


def _feature_bbox(feat):
    rings = (feat.get("geometry") or {}).get("rings", [])
    pts = [pt for ring in rings for pt in ring]
    if not pts:
        return None
    xs = [pt[0] for pt in pts]
    ys = [pt[1] for pt in pts]
    return (min(xs), min(ys), max(xs), max(ys))


def query_vgin_projects(bbox_wgs84, rest_url: str = VGIN_LIDAR_REST_URL) -> dict:
    """
    Reads the VGIN 'Project Downloads' layer for the AOI.
    Returns {VLPID: {"name", "year", "agency", "metadata_url"}} so tiles can show real project names.
    """
    projects = {}
    for feat in _vgin_query_features(vgin_layer_url(rest_url, VGIN_PROJECTS_LAYER_ID), bbox_wgs84,
                                     return_geometry=False, max_items=500):
        a = feat.get("attributes", {}) or {}
        vlpid = str(a.get("VLPID") or "").strip()
        if not vlpid:
            continue
        meta = ""
        for key in ("USGS_FTP", "VGIN_FTP", "NOAA_FTP"):
            meta = _extract_href(a.get(key))
            if meta:
                break
        projects[vlpid] = {
            "name": str(a.get("ProjectName") or "").strip(),
            "year": str(a.get("ProjectYear") or "").strip(),
            "agency": str(a.get("ProjectAgency") or "").strip(),
            "metadata_url": meta,
        }
    return projects


def query_vgin_rest(bbox_wgs84, rest_url: str, product_label: str = "", max_items: int = 5000) -> list:
    """
    Queries the same MapServer as the VGIN Virginia LiDAR Download Application:
      * Point clouds -> layer 1 'Download Tile Grid' (named with project info from layer 0 'Project Downloads').
      * DEMs         -> layer 2 'Download DEM Blocks' (true DEM block footprints, one row per GeoTIFF).
    """
    want_dem = "DEM" in (product_label or "").upper() or "ELEVATION MODEL" in (product_label or "").upper()

    try:
        projects = query_vgin_projects(bbox_wgs84, rest_url)
    except Exception:
        projects = {}

    results = []
    seen_urls = set()

    if want_dem:
        try:
            for feat in _vgin_query_features(vgin_layer_url(rest_url, VGIN_DEM_BLOCKS_LAYER_ID), bbox_wgs84,
                                             max_items=max_items):
                a = feat.get("attributes", {}) or {}
                dl_url = _extract_href(a.get("DEMDownload"))
                if not dl_url or dl_url in seen_urls:
                    continue
                seen_urls.add(dl_url)
                name = os.path.splitext(os.path.basename(urllib.parse.urlparse(dl_url).path))[0]
                results.append({
                    "source": "VGIN Virginia",
                    "title": name or f"VGIN_DEM_{a.get('OBJECTID', '')}",
                    "date": next((y for y in re.findall(r"(?:19|20)\d{2}", name)), "N/A"),
                    "format": "DEM (TIF)",
                    "size": "Varies",
                    "url": dl_url,
                    "bbox": _feature_bbox(feat),
                    "project": f"{str(a.get('DEMHost') or '').strip()} DEM block".strip(),
                    "info_url": "",
                })
            if results:
                return results[:max_items]
        except Exception:
            pass  # fall back to the DEM link on the tile grid

    for feat in _vgin_query_features(rest_url, bbox_wgs84, max_items=max_items):
        a = feat.get("attributes", {}) or {}
        if want_dem:
            dl_url = _extract_href(a.get("DEMDownload"))
            fmt = "DEM (TIF)"
        else:
            dl_url = _extract_href(a.get("PointCloudDownload"))
            fmt = str(a.get("PointCloudFormat") or "LAZ").upper()
        if not dl_url or dl_url in seen_urls:
            continue
        seen_urls.add(dl_url)

        tile_name = (a.get("TileName") or a.get("TILE_NAME") or a.get("Name")
                     or f"VGIN_Tile_{a.get('OBJECTID', '')}")
        vlpid = str(a.get("VLPID") or "").strip()
        proj = projects.get(vlpid, {})
        proj_name = proj.get("name") or (f"Project {vlpid}" if vlpid else "")
        year_val = str(a.get("ProjectYear") or a.get("YEAR") or proj.get("year") or "N/A")
        if want_dem:
            title = os.path.splitext(os.path.basename(urllib.parse.urlparse(dl_url).path))[0] or str(tile_name)
        else:
            title = f"{tile_name} ({proj_name})" if proj_name else str(tile_name)

        results.append({
            "source": "VGIN Virginia",
            "title": title,
            "date": year_val,
            "format": fmt,
            "size": "Varies",
            "url": dl_url,
            "bbox": _feature_bbox(feat),
            "project": " • ".join(x for x in (proj_name, proj.get("agency", ""), str(a.get("VComment") or "")) if x),
            "info_url": proj.get("metadata_url", ""),
        })

    return results[:max_items]

def extract_zip_payload(zip_path: str) -> list:
    """Extracts a downloaded .zip into a sibling folder (zip-slip safe) and returns usable data files."""
    wanted = DEM_EXTENSIONS + POINTCLOUD_EXTENSIONS
    out_dir = os.path.splitext(zip_path)[0]
    os.makedirs(out_dir, exist_ok=True)
    root = os.path.realpath(out_dir)
    found = []
    with zipfile.ZipFile(zip_path) as zf:
        for info in zf.infolist():
            if info.is_dir() or not info.filename.lower().endswith(wanted):
                continue
            target = os.path.realpath(os.path.join(out_dir, info.filename))
            if not target.startswith(root + os.sep):
                continue
            if not (os.path.exists(target) and os.path.getsize(target) == info.file_size):
                os.makedirs(os.path.dirname(target), exist_ok=True)
                with zf.open(info) as src, open(target, "wb") as dst:
                    shutil.copyfileobj(src, dst, 1048576)
            found.append(target)
    return found


# ==============================================================================
# BACKGROUND DOWNLOAD WORKER THREAD
# ==============================================================================

class DownloadWorker(QThread):
    progress_signal = pyqtSignal(int, str)
    finished_signal = pyqtSignal(list, list)

    def __init__(self, items_to_download: list, output_dir: str):
        super().__init__()
        self.items = items_to_download
        self.output_dir = output_dir
        self._is_cancelled = False

    def cancel(self):
        self._is_cancelled = True

    def _expand(self, local_path: str, item: dict, errors: list) -> list:
        """Unpacks .zip deliveries (common for DEMs) into their data files."""
        if not local_path.lower().endswith(".zip"):
            return [(local_path, item)]
        try:
            self.progress_signal.emit(-1, f"Extracting {os.path.basename(local_path)}...")
            files = extract_zip_payload(local_path)
            if not files:
                errors.append(f"{os.path.basename(local_path)}: zip contained no DEM / point-cloud files.")
            return [(fp, item) for fp in files]
        except Exception as ex:
            errors.append(f"{os.path.basename(local_path)}: zip extraction failed ({ex})")
            return []

    def run(self):
        downloaded_files = []
        errors = []
        # An exception escaping QThread.run aborts MicroStation, so always finish with a signal.
        try:
            self._run_downloads(downloaded_files, errors)
        except Exception as ex:
            write_error_log("DownloadWorker.run", repr(ex))
            errors.append(f"Download error: {ex}")
        self.finished_signal.emit(downloaded_files, errors)

    def _run_downloads(self, downloaded_files: list, errors: list):
        total = len(self.items)

        os.makedirs(self.output_dir, exist_ok=True)

        for idx, item in enumerate(self.items):
            if self._is_cancelled:
                break

            url = item.get("url", "").strip()
            title = item.get("title", f"tile_{idx}")

            if not url or not url.startswith(("http://", "https://", "ftp://")):
                errors.append(f"{title}: Missing or invalid download URL in service attributes.")
                continue

            parsed_path = urllib.parse.urlparse(url).path
            filename = sanitize_filename(urllib.parse.unquote(os.path.basename(parsed_path)))
            if not filename or "." not in filename:
                filename = f"{sanitize_filename(title)}.laz"

            local_path = os.path.join(self.output_dir, filename)
            part_path = local_path + ".part"

            if os.path.exists(local_path) and os.path.getsize(local_path) > 0:
                pct = int(((idx + 1) / total) * 100)
                self.progress_signal.emit(pct, f"Reusing already-downloaded tile: {filename}")
                trace(f"Reused existing download: {local_path}")
                downloaded_files.extend(self._expand(local_path, item, errors))
                continue

            self.progress_signal.emit(
                int((idx / total) * 100),
                f"Downloading ({idx + 1}/{total}): {filename}..."
            )

            try:
                completed = self._download_with_resume(url, part_path, filename, idx, total)
                if self._is_cancelled:
                    # Keep the .part so the next run resumes where this one stopped.
                    break
                if not completed:
                    errors.append(f"{filename}: download incomplete; it will resume on the next run.")
                    continue

                os.replace(part_path, local_path)
                downloaded_files.extend(self._expand(local_path, item, errors))
                pct = int(((idx + 1) / total) * 100)
                self.progress_signal.emit(pct, f"Completed: {filename}")

            except Exception as ex:
                errors.append(f"{filename}: {str(ex)}  (partial data kept; the next run resumes it)")

    def _download_with_resume(self, url: str, part_path: str, filename: str, idx: int, total: int,
                              max_attempts: int = 4) -> bool:
        """
        Streams `url` into `part_path`, resuming from any bytes already on disk via an HTTP Range
        request. Retries dropped connections. Returns True when the file is complete.
        """
        expected = 0
        last_error = None
        for attempt in range(max_attempts):
            if self._is_cancelled:
                return False
            have = os.path.getsize(part_path) if os.path.exists(part_path) else 0
            headers = {"User-Agent": "MicroStation-MSPy-LiDAR-Client/1.0"}
            if have:
                headers["Range"] = f"bytes={have}-"
            req = urllib.request.Request(url, headers=headers)
            try:
                response = urllib.request.urlopen(req, timeout=60)
            except urllib.error.HTTPError as http_err:
                if http_err.code == 416 and have:
                    # Range not satisfiable: the .part already holds the whole file.
                    return True
                last_error = http_err
                if http_err.code < 500:
                    raise
                time.sleep(2 * (attempt + 1))
                continue
            except (urllib.error.URLError, OSError) as net_err:
                last_error = net_err
                time.sleep(2 * (attempt + 1))
                continue

            try:
                with response:
                    status = getattr(response, "status", None) or response.getcode()
                    length = int(response.headers.get("Content-Length") or 0)
                    if have and status == 206:
                        mode = "ab"
                        expected = have + length if length else 0
                        if attempt == 0:
                            self.progress_signal.emit(
                                int((idx / total) * 100),
                                f"Resuming ({idx + 1}/{total}): {filename} from {have / 1048576:.1f} MB"
                            )
                    else:
                        # Server ignored the Range header (or nothing to resume): start over.
                        mode = "wb"
                        have = 0
                        expected = length
                    received = have
                    last_emit = received
                    with open(part_path, mode) as out_file:
                        while True:
                            if self._is_cancelled:
                                return False
                            chunk = response.read(262144)
                            if not chunk:
                                break
                            out_file.write(chunk)
                            received += len(chunk)
                            if expected and received - last_emit >= 2 * 1048576:
                                last_emit = received
                                frac = (idx + received / expected) / total
                                self.progress_signal.emit(
                                    int(frac * 100),
                                    f"Downloading ({idx + 1}/{total}): {filename} "
                                    f"{received / 1048576:.1f} / {expected / 1048576:.1f} MB"
                                )
                if not expected or received >= expected:
                    return True
                last_error = IOError(f"connection closed at {received:,} of {expected:,} bytes")
            except (OSError, http.client.HTTPException) as stream_err:
                last_error = stream_err
            time.sleep(2 * (attempt + 1))

        if last_error is not None:
            raise RuntimeError(f"{last_error} after {max_attempts} attempt(s)")
        return False


class ProcessWorker(QThread):
    """
    Runs disk processing off the UI thread: DEM crop/mosaic/reproject, VDOT interval
    auto-detection, contour tracing, and point-cloud crop/reproject/merge. No MicroStation API
    calls happen here; DGN writes are performed afterwards on the main thread.
    """
    progress_signal = pyqtSignal(int, str)
    finished_signal = pyqtSignal(object)

    def __init__(self, files: list, options: dict):
        super().__init__()
        self.files = list(files)
        self.opt = dict(options)
        self._is_cancelled = False

    def cancel(self):
        self._is_cancelled = True

    def _cancelled(self) -> bool:
        return self._is_cancelled

    def run(self):
        o = self.opt
        result = {"dem_files": [], "pc_files": [], "contour_jobs": [], "errors": [], "cancelled": False}
        try:
            raw_dems = [f for f in self.files if f.lower().endswith(DEM_EXTENSIONS)]
            raw_pcs = [f for f in self.files if f.lower().endswith(POINTCLOUD_EXTENSIONS)]
            bbox = o.get("bbox")
            trace(f"ProcessWorker start: dems={raw_dems} pcs={raw_pcs} options={ {k: v for k, v in o.items()} }")

            final_dems = raw_dems
            if raw_dems and o["process_dems"] and bbox:
                self.progress_signal.emit(-1, "Cropping, mosaicking & reprojecting DEM GeoTIFF(s)...")
                final_dems = process_and_mosaic_dems_on_disk(
                    dem_files=raw_dems, bbox_wgs84=bbox, target_epsg=o["epsg"],
                    reproject_to_state_plane=o["reproject_dem"], merge_mosaic=o["mosaic"],
                    convert_z_to_feet=o["convert_z"], output_dir=o["out_dir"]
                )
            result["dem_files"] = final_dems

            if final_dems and o["contours"]:
                for i, dem_fp in enumerate(final_dems):
                    if self._is_cancelled:
                        break
                    if not HAS_RASTERIO and not HAS_OSGEO_GDAL:
                        self.progress_signal.emit(-1, f"Reading DEM {os.path.basename(dem_fp)}...")
                        zf = 1.0 if (o["convert_z"] and dem_fp not in raw_dems) else None
                        try:
                            g = load_dem_grid_pil(dem_fp, bbox, zf)
                        except Exception as ex:
                            g = None
                            result["errors"].append(f"DEM read failed ({os.path.basename(dem_fp)}): {ex}")
                        if g is None:
                            continue
                        xs, ys, grid, src_crs, cell_ft = g
                        if o["auto_interval"]:
                            minor, major, terrain, _ = classify_vdot_terrain_from_grid(grid, cell_ft)
                            label = f"{terrain} -> {major:g}' Major / {minor:g}' Minor"
                        else:
                            minor, major = o["minor"], o["major"]
                            label = f"{major:g}' Major / {minor:g}' Minor"
                        self.progress_signal.emit(
                            -1, f"Tracing contours ({i + 1}/{len(final_dems)}) {os.path.basename(dem_fp)}: {label}"
                        )
                        polylines = compute_contour_polylines_from_grid(
                            xs, ys, grid, minor, o["smooth"], src_crs, o["epsg"])
                        trace(f"PIL DEM contours: {os.path.basename(dem_fp)} grid={grid.shape} "
                              f"cell={cell_ft:.2f}ft minor={minor} polylines={len(polylines)}")
                        if polylines:
                            result["contour_jobs"].append({
                                "dem": dem_fp, "minor": minor, "major": major, "label": label,
                                "auto": o["auto_interval"], "polylines": polylines
                            })
                        continue
                    # DEMs produced by our pipeline are already ftUS; raw ones are scaled in memory.
                    z_factor = 1.0 if (o["convert_z"] and dem_fp not in raw_dems) else _dem_z_factor(dem_fp)
                    if o["auto_interval"]:
                        minor, major, terrain, _ = classify_vdot_terrain_intervals_from_dem(dem_fp, z_factor)
                        label = f"{terrain} -> {major:g}' Major / {minor:g}' Minor"
                    else:
                        minor, major = o["minor"], o["major"]
                        label = f"{major:g}' Major / {minor:g}' Minor"
                    self.progress_signal.emit(
                        -1, f"Tracing contours ({i + 1}/{len(final_dems)}) {os.path.basename(dem_fp)}: {label}"
                    )
                    polylines = compute_contour_polylines(dem_fp, minor, o["epsg"], o["smooth"], z_factor)
                    if polylines:
                        result["contour_jobs"].append({
                            "dem": dem_fp, "minor": minor, "major": major, "label": label,
                            "auto": o["auto_interval"], "polylines": polylines
                        })

            final_pcs = raw_pcs
            if raw_pcs and bbox and not self._is_cancelled:
                self.progress_signal.emit(-1, "Processing LAZ/LAS point clouds (streaming)...")
                final_pcs = process_and_merge_pointclouds_on_disk(
                    pc_files=raw_pcs, bbox_wgs84=bbox, target_epsg=o["epsg"],
                    crop_on_disk=o["crop_pc"], merge_into_one=o["merge_pc"],
                    reproject_to_state_plane=o["reproject_pc"], convert_z_to_feet=o["convert_z"],
                    output_dir=o["out_dir"], cancel_cb=self._cancelled,
                    ground_only=o.get("ground_only", False)
                )
            result["pc_files"] = final_pcs

            if (o["contours"] and not result["contour_jobs"] and raw_pcs and bbox
                    and not self._is_cancelled):
                self.progress_signal.emit(-1, "Building ground surface from LiDAR for contours...")
                surf = build_ground_grid_from_las(raw_pcs, bbox, o["epsg"], cancel_cb=self._cancelled)
                if surf is not None and not self._is_cancelled:
                    xs, ys, grid, cell_ft = surf
                    if o["auto_interval"]:
                        minor, major, terrain, _ = classify_vdot_terrain_from_grid(grid, cell_ft)
                        label = f"{terrain} -> {major:g}' Major / {minor:g}' Minor"
                    else:
                        minor, major = o["minor"], o["major"]
                        label = f"{major:g}' Major / {minor:g}' Minor"
                    self.progress_signal.emit(-1, f"Tracing contours from LiDAR ground: {label}")
                    polylines = compute_contour_polylines_from_grid(xs, ys, grid, minor, o["smooth"])
                    trace(f"LiDAR ground contours: grid={grid.shape} cell={cell_ft:.2f}ft "
                          f"minor={minor} polylines={len(polylines)}")
                    if polylines:
                        result["contour_jobs"].append({
                            "dem": raw_pcs[0], "minor": minor, "major": major, "label": label,
                            "auto": o["auto_interval"], "polylines": polylines
                        })
        except Exception as ex:
            report_exception("ProcessWorker.run")
            result["errors"].append(f"Processing error: {ex}")
        result["cancelled"] = self._is_cancelled
        trace(f"ProcessWorker done: pc_files={result['pc_files']} dem_files={result['dem_files']} "
              f"contour_jobs={len(result['contour_jobs'])} errors={result['errors']} cancelled={result['cancelled']}")
        self.finished_signal.emit(result)


class SearchWorker(QThread):
    """Runs the web queries off the UI thread so the dialog never freezes during searches."""
    finished_signal = pyqtSignal(list, list)

    def __init__(self, bbox_wgs84, provider_choice: str, product_label: str, vgin_url: str):
        super().__init__()
        self.bbox_wgs84 = bbox_wgs84
        self.provider_choice = provider_choice
        self.product_label = product_label
        self.vgin_url = vgin_url

    def run(self):
        items, warnings = [], []
        if "USGS" in self.provider_choice or "Both" in self.provider_choice:
            try:
                items.extend(query_usgs_3dep(self.bbox_wgs84, self.product_label))
            except Exception as ex:
                warnings.append(f"USGS 3DEP Query Error: {ex}")
        if "VGIN" in self.provider_choice or "Both" in self.provider_choice:
            try:
                items.extend(query_vgin_rest(self.bbox_wgs84, self.vgin_url, self.product_label))
            except Exception as ex:
                warnings.append(f"VGIN REST Query Error: {ex}")
        self.finished_signal.emit(items, warnings)


# ==============================================================================
# MODERN UI THEME
# ==============================================================================

LIGHT_PALETTE = {
    "bg": "#f3f6fa", "card": "#ffffff", "border": "#e1e7ef", "text": "#1f2933", "muted": "#66788a",
    "input": "#ffffff", "input_border": "#cfd8e3", "hover": "#eef3f9", "hover_border": "#b3c2d4",
    "pressed": "#e2e9f2", "disabled_bg": "#f1f4f8", "disabled_text": "#98a2b3",
    "primary": "#0b5cad", "primary_hover": "#0a4f95", "accent": "#138a9e",
    "success": "#1f9d55", "success_hover": "#188547", "danger": "#c62f3b",
    "danger_border": "#f0b8bd", "danger_hover": "#fdecee", "btn_disabled": "#a9b8c8", "btn_disabled_text": "#eef2f6",
    "card_title": "#0b3d75", "section": "#344054", "status": "#475467",
    "header_a": "#0b3d75", "header_b": "#0b5cad", "header_c": "#138a9e", "header_sub": "#d6e6f7",
    "badge_ok_bg": "#d1f2e0", "badge_ok_fg": "#0f5132", "badge_miss_bg": "#ffe8bf", "badge_miss_fg": "#7a4a00",
    "bbox_model_bg": "#e8f1fc", "bbox_model_fg": "#0b5cad", "bbox_model_bd": "#c4dbf5",
    "bbox_fence_bg": "#e3f6ec", "bbox_fence_fg": "#13703c", "bbox_fence_bd": "#b9e6cc",
    "bbox_err_bg": "#fdecee", "bbox_err_fg": "#c62f3b", "bbox_err_bd": "#f5c2c7",
    "tab_text": "#526273", "tab_hover": "#e8eef5", "grid": "#eef2f6", "alt_row": "#f8fafc",
    "selection": "#dbeafc", "table_head": "#f3f6fa", "table_head_fg": "#475467",
    "progress_bg": "#e4eaf1", "ghost_hover": "#e8f1fc", "scroll": "#c5cfdb",
}

DARK_PALETTE = {
    "bg": "#0f141a", "card": "#18202a", "border": "#2a3542", "text": "#e4e9f0", "muted": "#94a3b8",
    "input": "#111821", "input_border": "#334155", "hover": "#223041", "hover_border": "#3f5168",
    "pressed": "#2a3a4e", "disabled_bg": "#1b232d", "disabled_text": "#5b6b7d",
    "primary": "#3b8ee6", "primary_hover": "#2f7fd4", "accent": "#22a6b8",
    "success": "#1f9d55", "success_hover": "#23b062", "danger": "#ff6b78",
    "danger_border": "#6b2a31", "danger_hover": "#3a1519", "btn_disabled": "#2c3846", "btn_disabled_text": "#6b7b8d",
    "card_title": "#8cc2ff", "section": "#cbd5e1", "status": "#a9b6c6",
    "header_a": "#0a2540", "header_b": "#0f4c8a", "header_c": "#0f7586", "header_sub": "#b9d3ee",
    "badge_ok_bg": "#12392a", "badge_ok_fg": "#6ee7a8", "badge_miss_bg": "#3d2a0c", "badge_miss_fg": "#fbbf5c",
    "bbox_model_bg": "#13263d", "bbox_model_fg": "#8cc2ff", "bbox_model_bd": "#1f3f63",
    "bbox_fence_bg": "#10301f", "bbox_fence_fg": "#6ee7a8", "bbox_fence_bd": "#1d5236",
    "bbox_err_bg": "#3a1519", "bbox_err_fg": "#ff8a94", "bbox_err_bd": "#5c2228",
    "tab_text": "#94a3b8", "tab_hover": "#1f2935", "grid": "#232d39", "alt_row": "#1c2530",
    "selection": "#1f3a5c", "table_head": "#1b232d", "table_head_fg": "#a9b6c6",
    "progress_bg": "#243040", "ghost_hover": "#13263d", "scroll": "#3a4757",
}

THEMES = {"light": LIGHT_PALETTE, "dark": DARK_PALETTE}


# Official VDOT logo (embedded so the macro has no external image dependency).
VDOT_LOGO_PNG_B64 = (
    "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"
    "EyCQLT5pPQAAAABJRU5ErkJggg=="
)
VDOT_ICON_PNG_B64 = (
    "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"
)


def build_qss(c: dict) -> str:
    """Builds the application stylesheet from a palette (light or dark)."""
    return f"""
QDialog {{ background: {c['bg']}; }}
QWidget {{ font-family: "Segoe UI", "Inter", sans-serif; font-size: 9.5pt; color: {c['text']}; }}
QToolTip {{ background: {c['card']}; color: {c['text']}; border: 1px solid {c['border']}; padding: 4px 6px; }}

QFrame#Header {{
    border-radius: 12px;
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 {c['header_a']}, stop:0.6 {c['header_b']}, stop:1 {c['header_c']});
}}
QLabel#HeaderTitle {{ color: white; font-size: 15pt; font-weight: 600; background: transparent; }}
QLabel#HeaderLogo {{ background: white; border-radius: 10px; padding: 8px 12px; }}
QLabel#HeaderSubtitle {{ color: {c['header_sub']}; font-size: 9pt; background: transparent; }}
QPushButton#ThemeToggle {{
    color: white; background: rgba(255, 255, 255, 0.16); border: 1px solid rgba(255, 255, 255, 0.35);
    border-radius: 14px; padding: 4px 14px; font-weight: 600; font-size: 9pt; min-height: 18px;
}}
QPushButton#ThemeToggle:hover {{ background: rgba(255, 255, 255, 0.28); }}
QPushButton#ThemeToggle:pressed {{ background: rgba(255, 255, 255, 0.36); }}
QLabel[badge="ok"] {{
    color: {c['badge_ok_fg']}; background: {c['badge_ok_bg']}; border-radius: 9px; padding: 2px 10px;
    font-size: 8.5pt; font-weight: 600;
}}
QLabel[badge="missing"] {{
    color: {c['badge_miss_fg']}; background: {c['badge_miss_bg']}; border-radius: 9px; padding: 2px 10px;
    font-size: 8.5pt; font-weight: 600;
}}

QFrame#Card {{ background: {c['card']}; border: 1px solid {c['border']}; border-radius: 10px; }}
QLabel#CardTitle {{ font-size: 10.5pt; font-weight: 600; color: {c['card_title']}; background: transparent; }}
QLabel#Hint {{ color: {c['muted']}; font-style: italic; background: transparent; }}
QLabel#SectionTitle {{ font-weight: 600; color: {c['section']}; padding-top: 4px; background: transparent; }}

QLabel#BBox {{ border-radius: 8px; padding: 6px 10px; font-family: "Consolas", monospace; font-size: 9pt; }}
QLabel#BBox[state="model"] {{ background: {c['bbox_model_bg']}; color: {c['bbox_model_fg']}; border: 1px solid {c['bbox_model_bd']}; }}
QLabel#BBox[state="fence"] {{ background: {c['bbox_fence_bg']}; color: {c['bbox_fence_fg']}; border: 1px solid {c['bbox_fence_bd']}; }}
QLabel#BBox[state="error"] {{ background: {c['bbox_err_bg']}; color: {c['bbox_err_fg']}; border: 1px solid {c['bbox_err_bd']}; }}
QLabel#FenceStatus {{ border-radius: 11px; padding: 3px 12px; font-weight: 600; font-size: 9pt; }}
QLabel#FenceStatus[state="none"] {{ background: {c['badge_miss_bg']}; color: {c['badge_miss_fg']}; }}
QLabel#FenceStatus[state="set"] {{ background: {c['bbox_fence_bg']}; color: {c['bbox_fence_fg']}; border: 1px solid {c['bbox_fence_bd']}; }}
QLabel#FenceStatus[state="picking"] {{ background: {c['bbox_model_bg']}; color: {c['bbox_model_fg']}; border: 1px solid {c['bbox_model_bd']}; }}
QFrame#FencePrompt {{ background: {c['card']}; border: 2px solid {c['primary']}; border-radius: 10px; }}

QLineEdit, QComboBox, QDoubleSpinBox {{
    background: {c['input']}; color: {c['text']}; border: 1px solid {c['input_border']};
    border-radius: 6px; padding: 5px 8px; min-height: 18px;
    selection-background-color: {c['selection']}; selection-color: {c['text']};
}}
QLineEdit:focus, QComboBox:focus, QDoubleSpinBox:focus {{ border: 1px solid {c['primary']}; }}
QLineEdit:disabled, QComboBox:disabled, QDoubleSpinBox:disabled {{ background: {c['disabled_bg']}; color: {c['disabled_text']}; }}
QComboBox::drop-down {{ border: none; width: 22px; }}
QComboBox QAbstractItemView {{
    background: {c['card']}; color: {c['text']}; border: 1px solid {c['border']};
    selection-background-color: {c['selection']}; selection-color: {c['text']}; outline: 0;
}}

QPushButton {{
    background: {c['card']}; color: {c['text']}; border: 1px solid {c['input_border']};
    border-radius: 6px; padding: 6px 14px; font-weight: 500;
}}
QPushButton:hover {{ background: {c['hover']}; border-color: {c['hover_border']}; }}
QPushButton:pressed {{ background: {c['pressed']}; }}
QPushButton:disabled {{ color: {c['disabled_text']}; background: {c['disabled_bg']}; border-color: {c['border']}; }}
QPushButton#Primary {{ background: {c['primary']}; color: white; border: none; font-weight: 600; }}
QPushButton#Primary:hover {{ background: {c['primary_hover']}; }}
QPushButton#Success {{ background: {c['success']}; color: white; border: none; font-weight: 600; padding: 8px 20px; }}
QPushButton#Success:hover {{ background: {c['success_hover']}; }}
QPushButton#Success:disabled, QPushButton#Primary:disabled {{ background: {c['btn_disabled']}; color: {c['btn_disabled_text']}; }}
QPushButton#Danger {{ color: {c['danger']}; border-color: {c['danger_border']}; }}
QPushButton#Danger:hover {{ background: {c['danger_hover']}; }}
QPushButton#Ghost {{ border: none; background: transparent; color: {c['primary']}; padding: 4px 8px; }}
QPushButton#Ghost:hover {{ background: {c['ghost_hover']}; }}

QTabWidget::pane {{ border: 1px solid {c['border']}; border-radius: 10px; background: {c['card']}; top: -1px; }}
QTabWidget QStackedWidget > QWidget {{ background: {c['card']}; }}
QTabBar::tab {{
    background: transparent; color: {c['tab_text']}; padding: 8px 18px; margin-right: 4px;
    border-top-left-radius: 8px; border-top-right-radius: 8px; font-weight: 500;
}}
QTabBar::tab:selected {{ background: {c['card']}; color: {c['primary']}; border: 1px solid {c['border']}; border-bottom: 2px solid {c['primary']}; }}
QTabBar::tab:hover:!selected {{ background: {c['tab_hover']}; }}

QTableWidget {{
    background: {c['card']}; color: {c['text']}; border: 1px solid {c['border']}; border-radius: 8px;
    gridline-color: {c['grid']}; alternate-background-color: {c['alt_row']};
    selection-background-color: {c['selection']}; selection-color: {c['text']};
}}
QHeaderView::section {{
    background: {c['table_head']}; color: {c['table_head_fg']}; font-weight: 600; border: none;
    border-bottom: 1px solid {c['border']}; padding: 6px 8px;
}}
QTableCornerButton::section {{ background: {c['table_head']}; border: none; }}

QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 2px; }}
QScrollBar::handle:vertical, QScrollBar::handle:horizontal {{ background: {c['scroll']}; border-radius: 4px; min-height: 24px; min-width: 24px; }}
QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}

QCheckBox {{ spacing: 8px; padding: 2px 0; background: transparent; }}
QCheckBox:disabled {{ color: {c['disabled_text']}; }}
QLabel {{ background: transparent; }}

QProgressBar {{
    background: {c['progress_bg']}; border: none; border-radius: 6px; height: 12px; text-align: center;
    color: {c['text']}; font-size: 8pt;
}}
QProgressBar::chunk {{
    border-radius: 6px;
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 {c['primary']}, stop:1 {c['accent']});
}}
QLabel#Status {{ color: {c['status']}; }}
QMessageBox {{ background: {c['bg']}; }}
"""


# Backwards-compatible alias (light theme).
MODERN_QSS = build_qss(LIGHT_PALETTE)


def _card(title: str = "", hint: str = "") -> tuple:
    frame = QFrame()
    frame.setObjectName("Card")
    lay = QVBoxLayout(frame)
    lay.setContentsMargins(14, 12, 14, 12)
    lay.setSpacing(8)
    if title:
        t = QLabel(title)
        t.setObjectName("CardTitle")
        lay.addWidget(t)
    if hint:
        h = QLabel(hint)
        h.setObjectName("Hint")
        h.setWordWrap(True)
        lay.addWidget(h)
    return frame, lay


def _section(text: str) -> QLabel:
    lbl = QLabel(text)
    lbl.setObjectName("SectionTitle")
    return lbl


def _badge(text: str, ok: bool) -> QLabel:
    lbl = QLabel(text)
    lbl.setProperty("badge", "ok" if ok else "missing")
    return lbl


def _pixmap_from_b64(data: str):
    """Decodes an embedded base64 PNG into a QPixmap (None if it cannot be decoded)."""
    try:
        pm = QPixmap()
        if pm.loadFromData(QByteArray.fromBase64(data.encode("ascii")), "PNG") and not pm.isNull():
            return pm
    except Exception:
        pass
    return None


def _repolish(widget):
    widget.style().unpolish(widget)
    widget.style().polish(widget)


# ==============================================================================
# PYQT5 DIALOG GUI
# ==============================================================================

class VirginiaLidarDownloaderDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(
            f"{APP_NAME} v{APP_VERSION} — Created by {APP_AUTHOR} — Build {APP_BUILD_DATE}"
        )
        icon_pm = _pixmap_from_b64(VDOT_ICON_PNG_B64)
        if icon_pm is not None:
            self.setWindowIcon(QIcon(icon_pm))
        self.resize(1080, 860)
        self.setMinimumSize(900, 700)
        self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint | Qt.WindowMinMaxButtonsHint)
        self._settings = QSettings("VDOT", "VA_LiDAR_Downloader")
        self.theme_mode = str(self._settings.value("theme", "light") or "light")
        if self.theme_mode not in THEMES:
            self.theme_mode = "light"
        self.setStyleSheet(build_qss(THEMES[self.theme_mode]))

        self.bbox_wgs84 = None
        self.active_uor_bounds = None
        self.extent_mode = "Model Extents"
        self.queried_items = []
        self.worker = None
        self.search_worker = None
        self.process_worker = None
        self._run_context = {}

        self._init_ui()
        self._update_theme_button()
        self._preselect_crs_from_dgn()
        self._populate_default_folder()
        self._restore_settings()
        self._use_model_extents()

        # Deliver Message Center notifications queued by worker threads (MicroStation API is main-thread only).
        self._notify_timer = QTimer(self)
        self._notify_timer.timeout.connect(flush_pending_notifications)
        self._notify_timer.start(250)

        # Place Fence round-trip state + live "fence set / no fence" indicator.
        self._fence_pick_active = False
        self._fence_pick_before = None
        self._fence_pick_deadline = 0.0
        self._fence_prompt = None
        self._fence_pick_timer = QTimer(self)
        self._fence_pick_timer.timeout.connect(self._poll_fence_pick)
        self._fence_status_timer = QTimer(self)
        self._fence_status_timer.timeout.connect(self._refresh_fence_status)
        self._fence_status_timer.start(1000)
        self._refresh_fence_status()

    # ------------------------------------------------------------------ THEME
    def _toggle_theme(self):
        self._apply_theme("dark" if self.theme_mode == "light" else "light")

    def _apply_theme(self, mode: str):
        self.theme_mode = mode if mode in THEMES else "light"
        self.setStyleSheet(build_qss(THEMES[self.theme_mode]))
        self._settings.setValue("theme", self.theme_mode)
        self._update_theme_button()
        for w in self.findChildren(QWidget):
            if w.property("badge") is not None or w.objectName() == "BBox":
                _repolish(w)

    # ------------------------------------------------------------------ SETTINGS
    def _persisted_widgets(self) -> list:
        """(settings key, widget) pairs remembered between sessions. Combos come first because the
        VDOT preset combo overwrites the interval spin boxes when it changes."""
        return [
            ("provider", self.provider_combo),
            ("product", self.product_combo),
            ("vdot_preset", self.vdot_preset_combo),
            ("vgin_url", self.vgin_url_edit),
            ("out_dir", self.dir_edit),
            ("crop_dem", self.crop_disk_geotiff_cb),
            ("mosaic_dem", self.mosaic_dems_cb),
            ("reproject_dem", self.reproject_dem_cb),
            ("convert_z", self.convert_z_feet_cb),
            ("contours", self.export_contours_cb),
            ("smooth", self.smooth_contours_cb),
            ("remove_old_contours", self.remove_old_contours_cb),
            ("minor_interval", self.minor_int_spin),
            ("major_interval", self.major_int_spin),
            ("label_major", self.label_major_cb),
            ("label_minor", self.label_minor_cb),
            ("label_spacing", self.label_spacing_spin),
            ("text_height", self.text_height_spin),
            ("mask_contours", self.mask_contours_cb),
            ("halo_padding", self.halo_padding_spin),
            ("crop_pc", self.crop_disk_pc_cb),
            ("merge_pc", self.merge_pc_cb),
            ("reproject_pc", self.reproject_pc_cb),
            ("ground_only", self.ground_only_cb),
            ("draw_footprints", self.draw_footprints_cb),
            ("auto_attach", self.auto_attach_cb),
            ("clip_to_fence", self.clip_to_fence_cb),
        ] + [(f"sym_{key}_{field}", w) for key, row in self.sym_widgets.items() for field, w in row.items()]

    def _restore_settings(self):
        for key, w in self._persisted_widgets():
            val = self._settings.value(f"options/{key}")
            if val is None:
                continue
            try:
                if isinstance(w, QCheckBox):
                    w.setChecked(str(val).lower() in ("true", "1"))
                elif isinstance(w, QComboBox):
                    idx = w.findText(str(val))
                    if idx >= 0:
                        w.setCurrentIndex(idx)
                    elif w.isEditable() and str(val).strip():
                        w.setEditText(str(val))
                elif isinstance(w, QDoubleSpinBox):
                    w.setValue(float(val))
                elif isinstance(w, QLineEdit):
                    if str(val).strip():
                        w.setText(str(val))
            except Exception:
                continue
        self._toggle_provider_fields()
        self._update_clip_checkbox_state(self.auto_attach_cb.isChecked())
        self._sync_dependencies()

    def _save_settings(self):
        try:
            for key, w in self._persisted_widgets():
                if isinstance(w, QCheckBox):
                    val = w.isChecked()
                elif isinstance(w, QComboBox):
                    val = w.currentText()
                elif isinstance(w, QDoubleSpinBox):
                    val = float(w.value())
                else:
                    val = w.text().strip()
                self._settings.setValue(f"options/{key}", val)
            self._settings.sync()
        except Exception:
            report_exception("_save_settings")

    def _use_dgn_default_folder(self):
        self._populate_default_folder()
        self._save_settings()

    def _update_theme_button(self):
        if not hasattr(self, "theme_btn"):
            return
        if self.theme_mode == "dark":
            self.theme_btn.setText("☀  Light mode")
            self.theme_btn.setToolTip("Switch to the light theme")
        else:
            self.theme_btn.setText("☾  Dark mode")
            self.theme_btn.setToolTip("Switch to the dark theme")

    def _preselect_crs_from_dgn(self):
        """Selects the CRS matching the DGN's geographic coordinate system, when it is one of the presets."""
        dgn_model, _, _ = get_active_model_and_uor()
        epsg = get_dgn_epsg(dgn_model) if dgn_model is not None else None
        if not epsg:
            return
        for i in range(self.crs_combo.count()):
            if self.crs_combo.itemText(i).split(" ")[0] == epsg:
                self.crs_combo.blockSignals(True)
                self.crs_combo.setCurrentIndex(i)
                self.crs_combo.blockSignals(False)
                return

    # ------------------------------------------------------------------ UI BUILD
    def _init_ui(self):
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(16, 16, 16, 12)
        main_layout.setSpacing(12)

        main_layout.addWidget(self._build_header())
        main_layout.addWidget(self._build_extent_card())

        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(False)
        self.tabs.addTab(self._build_search_tab(), "①  Search && Select")
        self.tabs.addTab(self._scrollable(self._build_dem_tab()), "②  DEM && Contours")
        self.tabs.addTab(self._build_pointcloud_tab(), "③  Point Cloud")
        self.tabs.addTab(self._build_output_tab(), "④  Output && DGN")
        main_layout.addWidget(self.tabs, 1)

        main_layout.addWidget(self._build_footer())

        for spin in self.findChildren(QDoubleSpinBox):
            spin.setButtonSymbols(QAbstractSpinBox.NoButtons)
            spin.setMinimumWidth(80)
            spin.setToolTip("Type a value or use the mouse wheel")

        self._apply_tooltips()
        self._wire_dependencies()
        self._on_vdot_preset_changed()
        self._toggle_provider_fields()

    def _apply_tooltips(self):
        """Hover explanations for every control. Spin boxes keep the 'type or scroll' hint."""
        tips = {
            "search_btn": "Queries USGS 3DEP and/or VGIN for every LiDAR tile that overlaps the fence or area,\n"
                          "and lists them below. Nothing is downloaded yet.",
            "download_btn": "Downloads the checked tiles, then crops, reprojects, builds contours and labels,\n"
                            "and attaches the results to the active DGN, using the options on each tab.",
            "cancel_btn": "Stops the current search or download after the file in progress.\n"
                          "Files already finished stay in the download folder.",
            "close_btn": "Closes the VA LiDAR Downloader. Your options and folder are saved for next time.",
            "provider_combo": "Where to search for LiDAR:\n"
                              "• USGS 3DEP – The National Map (nationwide)\n"
                              "• VGIN – Virginia GIS Clearinghouse (Virginia projects)\n"
                              "• Both – search both and combine the results",
            "product_combo": "Type of USGS data to search for: point clouds (LAZ/LAS) or bare-earth DEM rasters.",
            "dir_edit": "Folder where downloaded and processed files are saved.\n"
                        "Tiles already in this folder are reused, and partial downloads resume.",
            "crop_disk_geotiff_cb": "Cuts each downloaded DEM down to the fence or area so the files are\n"
                                    "smaller and faster to work with.",
            "mosaic_dems_cb": "Combines all DEM tiles into one seamless GeoTIFF instead of separate tiles.",
            "reproject_dem_cb": "Converts the DEM to the Virginia State Plane zone chosen in Target CRS\n"
                                "(US Survey Feet) so it lines up with your design.",
            "convert_z_feet_cb": "Converts elevations from meters to US Survey Feet.\n"
                                 "The source unit is detected automatically, so feet data is not converted twice.",
            "export_contours_cb": "Creates 3D major and minor contour lines from the DEM in the active model,\n"
                                  "on the levels chosen under Contour symbology (GIS_USGS_* by default).",
            "smooth_contours_cb": "Lightly smooths the terrain before contouring, which removes jagged,\n"
                                  "noisy contour lines. Turn it off to follow the raw data exactly.",
            "vdot_preset_combo": "VDOT contour interval standard for the terrain type.\n"
                                 "'Auto-Detect' picks Flat / Rolling / Steep from the DEM slope.\n"
                                 "'Custom User Interval' lets you type your own minor and major intervals.",
            "minor_int_spin": "Elevation difference between minor contour lines, in feet.\n"
                              "Editable when 'Custom User Interval' is selected.",
            "major_int_spin": "Elevation difference between major (index) contour lines, in feet.\n"
                              "Editable when 'Custom User Interval' is selected.",
            "label_major_cb": "Places elevation text along the major contour lines, on the Major labels level.",
            "label_minor_cb": "Also places elevation text along the minor contour lines, on the Minor labels level.\n"
                              "Off by default to keep plans readable.",
            "label_spacing_spin": "Distance between elevation labels along each major contour, in feet.",
            "text_height_spin": "Height of the elevation label text, in feet.",
            "mask_contours_cb": "Breaks the contour line under each label and adds a halo mask\n"
                                "so the elevation text is easy to read.",
            "halo_padding_spin": "Extra clear space around each label, in feet.",
            "crop_disk_pc_cb": "Cuts each downloaded point cloud down to the fence or area,\n"
                               "which makes the files much smaller.",
            "merge_pc_cb": "Combines all cropped point cloud tiles into one file,\n"
                           "VA_LiDAR_Merged_Cropped.laz, for a single attachment.",
            "reproject_pc_cb": "Converts the point cloud to the Virginia State Plane zone chosen in Target CRS\n"
                               "(US Survey Feet) so it lines up with your design.",
            "crs_combo": "Coordinate system for the output files: Virginia State Plane North or South (ftUS).\n"
                         "Pre-selected from the active DGN's coordinate system when one is assigned.",
            "draw_footprints_cb": f"Draws the outline of each downloaded tile on level {INDEX_LEVEL_NAME}.",
            "auto_attach_cb": "Attaches the results to the active DGN: DEMs as a raster, and point clouds as POD.\n"
                              "LAS/LAZ files open MicroStation's POD Convert dialog first.",
            "clip_to_fence_cb": "Clips the attached point clouds and rasters to the fence,\n"
                                f"so only the area of interest is displayed (level {FENCE_CLIP_LEVEL_NAME}).",
        }
        for name, text in tips.items():
            w = getattr(self, name, None)
            if w is None:
                continue
            if isinstance(w, QDoubleSpinBox):
                text += "\nType a value or use the mouse wheel."
            w.setToolTip(text)

        tab_tips = [
            "Search for LiDAR tiles in your area and choose which to download.",
            "DEM processing and VDOT contour and label settings.",
            "Point cloud (LAZ/LAS) cropping, merging, reprojection and ground filtering.",
            "Download folder and how the results are placed in the DGN.",
        ]
        for i, text in enumerate(tab_tips):
            if i < self.tabs.count():
                self.tabs.setTabToolTip(i, text)
        self.table.setToolTip("Check the tiles to download. Double-click a row to open its metadata page.")

    def _build_header(self) -> QFrame:
        header = QFrame()
        header.setObjectName("Header")
        lay = QHBoxLayout(header)
        lay.setContentsMargins(20, 14, 20, 14)
        lay.setSpacing(16)

        logo_pm = _pixmap_from_b64(VDOT_LOGO_PNG_B64)
        if logo_pm is not None:
            logo = QLabel()
            logo.setObjectName("HeaderLogo")
            dpr = max(1.0, float(self.devicePixelRatioF()))
            scaled = logo_pm.scaledToHeight(int(46 * dpr), Qt.SmoothTransformation)
            scaled.setDevicePixelRatio(dpr)
            logo.setPixmap(scaled)
            logo.setToolTip("Virginia Department of Transportation")
            lay.addWidget(logo, 0, Qt.AlignVCenter)

        text_col = QVBoxLayout()
        text_col.setSpacing(2)
        title = QLabel(f"{APP_NAME}  v{APP_VERSION}")
        title.setObjectName("HeaderTitle")
        subtitle = QLabel("USGS 3DEP + VGIN  •  VA State Plane (ftUS)  •  VDOT contour standards  •  MicroStation")
        subtitle.setObjectName("HeaderSubtitle")
        credit = QLabel(f"Created by {APP_AUTHOR}  •  Version {APP_VERSION}  •  Build {APP_BUILD_DATE}")
        credit.setObjectName("HeaderSubtitle")
        text_col.addWidget(title)
        text_col.addWidget(subtitle)
        text_col.addWidget(credit)
        lay.addLayout(text_col, 1)

        badge_col = QVBoxLayout()
        badge_col.setSpacing(4)
        self.theme_btn = QPushButton()
        self.theme_btn.setObjectName("ThemeToggle")
        self.theme_btn.setCursor(Qt.PointingHandCursor)
        self.theme_btn.clicked.connect(self._toggle_theme)
        badge_col.addWidget(self.theme_btn, 0, Qt.AlignRight)
        badge_col.addSpacing(4)
        raster, pc, contour = get_raster_engine_status(), get_pointcloud_engine_status(), get_contour_engine_status()
        for label, engine in (("Raster", raster), ("Point Cloud", pc), ("Contours", contour)):
            ok = not engine.startswith("None")
            b = _badge(f"{label}: {engine if ok else 'not installed'}", ok)
            tips = {
                "Pillow (read-only)": "DEMs are read with Pillow for contours. Cropping, mosaicking and "
                                      "reprojecting DEM files needs 'rasterio' (DEMs attach uncropped).",
                "contourpy": "Contours traced with contourpy from the DEM (Pillow/rasterio) or "
                             "from LiDAR ground points (laspy).",
                "matplotlib": "Contours traced with matplotlib from the DEM (Pillow/rasterio) or "
                              "from LiDAR ground points (laspy).",
            }
            b.setToolTip(tips.get(engine, engine))
            badge_col.addWidget(b, 0, Qt.AlignRight)
        lay.addLayout(badge_col)
        return header

    def _build_extent_card(self) -> QFrame:
        card, lay = _card("Area of Interest & Target CRS")

        row = QHBoxLayout()
        row.setSpacing(8)
        row.addWidget(QLabel("Target CRS:"))
        self.crs_combo = QComboBox()
        self.crs_combo.addItems([
            "EPSG:2284 (NAD83 / Virginia South - ftUS)",
            "EPSG:2283 (NAD83 / Virginia North - ftUS)",
            "EPSG:6595 (NAD83(2011) / Virginia South - ftUS)",
            "EPSG:6593 (NAD83(2011) / Virginia North - ftUS)"
        ])
        self.crs_combo.currentIndexChanged.connect(self._recompute_current_extent)
        row.addWidget(self.crs_combo, 1)

        self.place_fence_btn = QPushButton("✎  Place Fence")
        self.place_fence_btn.setObjectName("Primary")
        self.place_fence_btn.setToolTip(
            "Hides this window and starts MicroStation's Place Fence tool.\n"
            "As soon as the fence is placed, the tool comes back and uses it as the area of interest."
        )
        self.place_fence_btn.clicked.connect(self._place_fence)
        row.addWidget(self.place_fence_btn)

        self.fence_btn = QPushButton("⬚  Use Active Fence")
        self.fence_btn.setObjectName("Primary")
        self.fence_btn.setToolTip("Use the active MicroStation fence as the search, crop and clip boundary.")
        self.fence_btn.clicked.connect(self._use_active_fence)
        row.addWidget(self.fence_btn)

        self.model_ext_btn = QPushButton("▣  Use Model Extents")
        self.model_ext_btn.setToolTip("Use the range of all graphics in the active model.")
        self.model_ext_btn.clicked.connect(self._use_model_extents)
        row.addWidget(self.model_ext_btn)
        lay.addLayout(row)

        status_row = QHBoxLayout()
        status_row.setSpacing(8)
        self.fence_status_label = QLabel("○  No fence set")
        self.fence_status_label.setObjectName("FenceStatus")
        self.fence_status_label.setProperty("state", "none")
        status_row.addWidget(self.fence_status_label)
        self.fence_hint_label = QLabel("Click 'Place Fence' to draw one in MicroStation.")
        self.fence_hint_label.setObjectName("Hint")
        status_row.addWidget(self.fence_hint_label)
        status_row.addStretch()
        lay.addLayout(status_row)

        self.bbox_label = QLabel("WGS84 Bounding Box: Not computed")
        self.bbox_label.setObjectName("BBox")
        self.bbox_label.setProperty("state", "model")
        self.bbox_label.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.bbox_label.setWordWrap(True)
        lay.addWidget(self.bbox_label)
        return card

    def _build_search_tab(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(14, 14, 14, 14)
        lay.setSpacing(10)

        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(8)
        grid.addWidget(QLabel("Data Provider:"), 0, 0)
        self.provider_combo = QComboBox()
        self.provider_combo.addItems([
            "Both (USGS 3DEP + VGIN Virginia)",
            "USGS 3DEP Only (The National Map)",
            "VGIN Only (Virginia GIS Clearinghouse)"
        ])
        self.provider_combo.currentIndexChanged.connect(self._toggle_provider_fields)
        grid.addWidget(self.provider_combo, 0, 1)

        grid.addWidget(QLabel("Product:"), 0, 2)
        self.product_combo = QComboBox()
        self.product_combo.addItems(list(USGS_DATASETS.keys()))
        grid.addWidget(self.product_combo, 0, 3)

        grid.addWidget(QLabel("VGIN REST Endpoint:"), 1, 0)
        self.vgin_url_edit = QLineEdit(VGIN_LIDAR_REST_URL)
        self.vgin_url_edit.setToolTip("ArcGIS REST /query endpoint for the VGIN LiDAR tile index.")
        grid.addWidget(self.vgin_url_edit, 1, 1, 1, 2)

        self.search_btn = QPushButton("Search Intersecting Tiles")
        self.search_btn.setObjectName("Primary")
        self.search_btn.clicked.connect(self._search_tiles)
        grid.addWidget(self.search_btn, 1, 3)
        grid.setColumnStretch(1, 2)
        grid.setColumnStretch(3, 1)
        lay.addLayout(grid)

        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(["", "Source", "Tile / Dataset Title", "Date / Year", "Format", "Size"])
        hdr = self.table.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.Stretch)
        for c in (3, 4, 5):
            hdr.setSectionResizeMode(c, QHeaderView.ResizeToContents)
        self.table.verticalHeader().setVisible(False)
        self.table.setShowGrid(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.itemChanged.connect(self._update_selection_count)
        self.table.cellDoubleClicked.connect(self._open_tile_info)
        lay.addWidget(self.table, 1)

        sel_row = QHBoxLayout()
        btn_sel_all = QPushButton("Select All")
        btn_sel_all.setObjectName("Ghost")
        btn_sel_all.setToolTip("Check every tile in the list so all of them are downloaded.")
        btn_sel_all.clicked.connect(lambda: self._set_all_checked(True))
        btn_unsel_all = QPushButton("Deselect All")
        btn_unsel_all.setObjectName("Ghost")
        btn_unsel_all.setToolTip("Uncheck every tile in the list. Then check only the tiles you want.")
        btn_unsel_all.clicked.connect(lambda: self._set_all_checked(False))
        sel_row.addWidget(btn_sel_all)
        sel_row.addWidget(btn_unsel_all)
        self.draw_index_btn = QPushButton("▦  Draw LiDAR Index")
        self.draw_index_btn.setObjectName("Primary")
        self.draw_index_btn.setToolTip(
            f"Draws red, labeled tile outlines for every tile covering the area on level {INDEX_LEVEL_NAME}.\n"
            "Searches first if no tiles are listed. Replaces any index previously drawn by this tool.\n"
            "Nothing is downloaded."
        )
        self.draw_index_btn.clicked.connect(self._draw_lidar_index)
        sel_row.addWidget(self.draw_index_btn)
        self.vgin_app_btn = QPushButton("🌐  VGIN LiDAR Web App")
        self.vgin_app_btn.setObjectName("Ghost")
        self.vgin_app_btn.setToolTip(
            "Opens the official VGIN Virginia LiDAR Download Application in your browser:\n"
            f"{VGIN_LIDAR_APP_URL}\n"
            "This tool searches the same VGIN service (tile grid, DEM blocks and project info)."
        )
        self.vgin_app_btn.clicked.connect(self._open_vgin_app)
        sel_row.addWidget(self.vgin_app_btn)
        sel_row.addStretch()
        self.selection_count_label = QLabel("No tiles loaded")
        self.selection_count_label.setObjectName("Hint")
        sel_row.addWidget(self.selection_count_label)
        lay.addLayout(sel_row)
        return page

    @staticmethod
    def _scrollable(page: QWidget) -> QScrollArea:
        """Keeps a tall tab at its natural size; scrolls instead of squashing rows on short screens."""
        area = QScrollArea()
        area.setWidgetResizable(True)
        area.setFrameShape(QFrame.NoFrame)
        area.setStyleSheet("QScrollArea, QScrollArea > QWidget > QWidget { background: transparent; }")
        area.setWidget(page)
        return area

    def _build_dem_tab(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(14, 14, 14, 14)
        lay.setSpacing(6)

        lay.addWidget(_section("DEM GeoTIFF processing"))
        self.crop_disk_geotiff_cb = QCheckBox("Crop DEM GeoTIFFs on disk to Fence / AOI boundary")
        self.crop_disk_geotiff_cb.setChecked(True)
        lay.addWidget(self.crop_disk_geotiff_cb)

        dem_row = QHBoxLayout()
        dem_row.setContentsMargins(24, 0, 0, 0)
        self.mosaic_dems_cb = QCheckBox("Merge tiles into one mosaic")
        self.mosaic_dems_cb.setChecked(True)
        self.reproject_dem_cb = QCheckBox("Reproject XY to VA State Plane (ftUS)")
        self.reproject_dem_cb.setChecked(True)
        dem_row.addWidget(self.mosaic_dems_cb)
        dem_row.addWidget(self.reproject_dem_cb)
        dem_row.addStretch()
        lay.addLayout(dem_row)

        self.convert_z_feet_cb = QCheckBox("Convert Z elevations to US Survey Feet  (source vertical unit auto-detected; DEMs and point clouds)")
        self.convert_z_feet_cb.setChecked(True)
        lay.addWidget(self.convert_z_feet_cb)

        lay.addSpacing(8)
        lay.addWidget(_section("VDOT contours"))
        top = QHBoxLayout()
        self.export_contours_cb = QCheckBox("Export 3D Major / Minor contours into the active DGN")
        self.export_contours_cb.setChecked(True)
        self.smooth_contours_cb = QCheckBox("Smooth DEM before contouring")
        self.smooth_contours_cb.setChecked(True)
        top.addWidget(self.export_contours_cb)
        top.addWidget(self.smooth_contours_cb)
        top.addStretch()
        lay.addLayout(top)

        self.remove_old_contours_cb = QCheckBox(
            "Remove previous contours && labels before writing new ones  (contour symbology levels)"
        )
        self.remove_old_contours_cb.setChecked(True)
        self.remove_old_contours_cb.setToolTip(
            "Deletes every element on the four contour symbology levels (and the old SURVEY_LiDAR_Contours_*\n"
            "levels) in the active model, but only when this run actually produces new contours."
        )
        self.remove_old_contours_cb.setContentsMargins(24, 0, 0, 0)
        lay.addWidget(self.remove_old_contours_cb)

        grid = QGridLayout()
        grid.setContentsMargins(24, 4, 0, 0)
        grid.setHorizontalSpacing(10)
        grid.addWidget(QLabel("Terrain standard:"), 0, 0)
        self.vdot_preset_combo = QComboBox()
        self.vdot_preset_combo.addItems(list(VDOT_CONTOUR_PRESETS.keys()))
        self.vdot_preset_combo.currentIndexChanged.connect(self._on_vdot_preset_changed)
        grid.addWidget(self.vdot_preset_combo, 0, 1, 1, 5)

        grid.addWidget(QLabel("Minor (ft):"), 1, 0)
        self.minor_int_spin = QDoubleSpinBox()
        self.minor_int_spin.setRange(0.25, 50.0)
        self.minor_int_spin.setSingleStep(0.5)
        self.minor_int_spin.setValue(2.0)
        self.minor_int_spin.setEnabled(False)
        grid.addWidget(self.minor_int_spin, 1, 1)
        grid.addWidget(QLabel("Major (ft):"), 1, 2)
        self.major_int_spin = QDoubleSpinBox()
        self.major_int_spin.setRange(1.0, 250.0)
        self.major_int_spin.setSingleStep(1.0)
        self.major_int_spin.setValue(10.0)
        self.major_int_spin.setEnabled(False)
        grid.addWidget(self.major_int_spin, 1, 3)

        grid.setColumnStretch(5, 1)
        lay.addLayout(grid)

        self.vdot_use_case_label = QLabel("")
        self.vdot_use_case_label.setObjectName("Hint")
        self.vdot_use_case_label.setWordWrap(True)
        self.vdot_use_case_label.setContentsMargins(24, 0, 0, 0)
        lay.addWidget(self.vdot_use_case_label)

        lay.addSpacing(8)
        lay.addWidget(_section("Elevation labels & masking"))
        lbl_row = QHBoxLayout()
        self.label_major_cb = QCheckBox("Label major contours")
        self.label_major_cb.setChecked(True)
        lbl_row.addWidget(self.label_major_cb)
        self.label_minor_cb = QCheckBox("Label minor contours")
        self.label_minor_cb.setChecked(False)
        lbl_row.addWidget(self.label_minor_cb)
        lbl_row.addStretch()
        lbl_row.addWidget(QLabel("Spacing (ft):"))
        self.label_spacing_spin = QDoubleSpinBox()
        self.label_spacing_spin.setRange(50.0, 5000.0)
        self.label_spacing_spin.setSingleStep(50.0)
        self.label_spacing_spin.setValue(500.0)
        lbl_row.addWidget(self.label_spacing_spin)
        lbl_row.addWidget(QLabel("Text height (ft):"))
        self.text_height_spin = QDoubleSpinBox()
        self.text_height_spin.setRange(0.5, 30.0)
        self.text_height_spin.setSingleStep(0.5)
        self.text_height_spin.setValue(2.5)
        lbl_row.addWidget(self.text_height_spin)
        lay.addLayout(lbl_row)

        mask_row = QHBoxLayout()
        self.mask_contours_cb = QCheckBox("Break contour lines && add halo mask behind labels")
        self.mask_contours_cb.setChecked(True)
        mask_row.addWidget(self.mask_contours_cb)
        mask_row.addStretch()
        mask_row.addWidget(QLabel("Halo padding (ft):"))
        self.halo_padding_spin = QDoubleSpinBox()
        self.halo_padding_spin.setRange(0.25, 15.0)
        self.halo_padding_spin.setSingleStep(0.25)
        self.halo_padding_spin.setValue(1.5)
        mask_row.addWidget(self.halo_padding_spin)
        lay.addLayout(mask_row)

        lay.addSpacing(8)
        lay.addWidget(_section("Contour symbology"))
        lay.addLayout(self._build_symbology_grid())

        lay.addStretch()
        return page

    def _build_symbology_grid(self) -> QGridLayout:
        """Level / Color / Line style / Weight for the major & minor contour lines and labels."""
        grid = QGridLayout()
        grid.setContentsMargins(24, 4, 0, 0)
        grid.setHorizontalSpacing(8)
        grid.setVerticalSpacing(4)
        for col, head in enumerate(("", "Level", "Color", "Line style", "Weight")):
            if head:
                lbl = QLabel(head)
                lbl.setObjectName("Hint")
                grid.addWidget(lbl, 0, col)

        dgn_file = None
        try:
            _, dgn_file, _ = get_active_model_and_uor()
        except Exception:
            pass
        style_names = list_line_style_names(dgn_file)

        self.sym_widgets = {}
        for r, (key, caption, lvl, clr, ls, wt) in enumerate(CONTOUR_SYMBOLOGY_ROWS, start=1):
            grid.addWidget(QLabel(caption + ":"), r, 0)

            lvl_combo = QComboBox()
            lvl_combo.setEditable(True)
            lvl_combo.addItems(list(CONTOUR_LEVEL_CHOICES))
            lvl_combo.setEditText(lvl)
            lvl_combo.setToolTip("Pick a GIS_USGS level or type another level name.\n"
                                 "The level is created in the DGN if it does not exist.")

            clr_combo = QComboBox()
            clr_combo.setEditable(True)
            for name, idx in CONTOUR_COLOR_CHOICES.items():
                clr_combo.addItem(name, idx)
            i = clr_combo.findData(clr)
            if i >= 0:
                clr_combo.setCurrentIndex(i)
            else:
                clr_combo.setEditText(str(clr))
            clr_combo.setToolTip("MicroStation color-table index (0-254). Pick a color or type a number.")

            ls_combo = QComboBox()
            ls_combo.setEditable(True)
            ls_combo.addItems(style_names)
            ls_combo.setEditText(ls)
            ls_combo.setToolTip("Line style: 0-7 or a named line style from the DGN / workspace.")

            wt_combo = QComboBox()
            wt_combo.addItems([str(n) for n in range(32)])
            wt_combo.setCurrentIndex(int(wt))
            wt_combo.setToolTip("Line weight (0-31).")

            # Size to a fixed character count (not the longest item) so the tab fits; the popup still shows full names.
            for w, chars in ((lvl_combo, 32), (clr_combo, 12), (ls_combo, 10)):
                w.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
                w.setMinimumContentsLength(chars)
                w.view().setMinimumWidth(w.view().sizeHintForColumn(0) + 24)
            for c, w in enumerate((lvl_combo, clr_combo, ls_combo, wt_combo), start=1):
                grid.addWidget(w, r, c)
            self.sym_widgets[key] = {"level": lvl_combo, "color": clr_combo, "style": ls_combo, "weight": wt_combo}

        reset_btn = QPushButton("Reset to defaults")
        reset_btn.setToolTip("Puts the GIS_USGS levels, colors, line styles and weights back.")
        reset_btn.clicked.connect(self._reset_symbology)
        grid.addWidget(reset_btn, len(CONTOUR_SYMBOLOGY_ROWS) + 1, 1, 1, 1, Qt.AlignLeft)
        grid.setColumnStretch(5, 1)
        return grid

    def _reset_symbology(self):
        for key, row in default_contour_symbology().items():
            w = self.sym_widgets[key]
            w["level"].setEditText(row["level"])
            i = w["color"].findData(row["color"])
            if i >= 0:
                w["color"].setCurrentIndex(i)
            else:
                w["color"].setEditText(str(row["color"]))
            w["style"].setEditText(row["style"])
            w["weight"].setCurrentIndex(int(row["weight"]))

    def _contour_symbology(self) -> dict:
        """Reads the symbology grid (raw text; write_contours_into_dgn validates)."""
        return {key: {"level": w["level"].currentText().strip(),
                      "color": w["color"].currentText().strip(),
                      "style": w["style"].currentText().strip(),
                      "weight": w["weight"].currentText().strip()}
                for key, w in self.sym_widgets.items()}

    def _symbology_problems(self) -> list:
        problems = []
        for key, caption, *_ in CONTOUR_SYMBOLOGY_ROWS:
            row = self._contour_symbology()[key]
            if not row["level"]:
                problems.append(f"{caption}: level name is empty.")
            if _sym_int(row["color"], -1, 0, 254) < 0:
                problems.append(f"{caption}: color must be a number from 0 to 254.")
            if _sym_int(row["weight"], -1, 0, 31) < 0:
                problems.append(f"{caption}: weight must be from 0 to 31.")
        return problems

    def _build_pointcloud_tab(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(14, 14, 14, 14)
        lay.setSpacing(6)

        lay.addWidget(_section("LAZ / LAS processing"))
        self.crop_disk_pc_cb = QCheckBox("Crop downloaded LAZ/LAS point clouds on disk to Fence / AOI boundary")
        self.crop_disk_pc_cb.setChecked(True)
        lay.addWidget(self.crop_disk_pc_cb)

        self.merge_pc_cb = QCheckBox("Merge cropped tiles into ONE combined file (VA_LiDAR_Merged_Cropped.laz)")
        self.merge_pc_cb.setChecked(True)
        lay.addWidget(self.merge_pc_cb)

        self.reproject_pc_cb = QCheckBox("Reproject point cloud XY to VA State Plane (ftUS)")
        self.reproject_pc_cb.setChecked(True)
        lay.addWidget(self.reproject_pc_cb)

        self.ground_only_cb = QCheckBox("Ground only — keep Class 2 (bare-earth) points, drop vegetation/buildings")
        self.ground_only_cb.setToolTip(
            "Filters the output LAZ/LAS to ASPRS Classification 2 (Ground). Output files get a '_Ground' tag.\n"
            "Contours from LiDAR always use ground points when the tile is classified."
        )
        lay.addWidget(self.ground_only_cb)

        hint = QLabel(
            "Tip: install 'laspy[lazrs]' for LAZ output. Without a LAZ backend the merged file is written as .las. "
            "Large tiles are loaded into memory — keep the fence tight for big projects."
        )
        hint.setObjectName("Hint")
        hint.setWordWrap(True)
        lay.addSpacing(6)
        lay.addWidget(hint)
        lay.addStretch()
        return page

    def _build_output_tab(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(14, 14, 14, 14)
        lay.setSpacing(6)

        lay.addWidget(_section("Download folder"))
        dir_row = QHBoxLayout()
        self.dir_edit = QLineEdit()
        dir_row.addWidget(self.dir_edit, 1)
        browse_btn = QPushButton("Browse…")
        browse_btn.setToolTip("Choose the folder where downloaded and processed LiDAR files are saved.")
        browse_btn.clicked.connect(self._browse_folder)
        dir_row.addWidget(browse_btn)
        open_btn = QPushButton("Open")
        open_btn.setToolTip("Open the download folder in Explorer")
        open_btn.clicked.connect(self._open_folder)
        dir_row.addWidget(open_btn)
        dgn_btn = QPushButton("DGN default")
        dgn_btn.setToolTip("Reset to the LiDAR_Downloads folder beside the active DGN")
        dgn_btn.clicked.connect(self._use_dgn_default_folder)
        dir_row.addWidget(dgn_btn)
        lay.addLayout(dir_row)
        remembered = QLabel("Options and this folder are remembered between sessions.")
        remembered.setObjectName("Hint")
        lay.addWidget(remembered)

        lay.addSpacing(8)
        lay.addWidget(_section("MicroStation integration"))
        self.draw_footprints_cb = QCheckBox(f"Draw tile index footprints  (level {INDEX_LEVEL_NAME})")
        self.draw_footprints_cb.setChecked(True)
        lay.addWidget(self.draw_footprints_cb)

        self.auto_attach_cb = QCheckBox("Attach point cloud (opens POD Convert for .las/.laz) && mosaic DEM (.tif) to the active DGN")
        self.auto_attach_cb.setChecked(True)
        self.auto_attach_cb.toggled.connect(self._update_clip_checkbox_state)
        lay.addWidget(self.auto_attach_cb)

        self.clip_to_fence_cb = QCheckBox(
            f"Clip attached point clouds && rasters to the fence  (level {FENCE_CLIP_LEVEL_NAME})"
        )
        self.clip_to_fence_cb.setChecked(True)
        self.clip_to_fence_cb.setContentsMargins(24, 0, 0, 0)
        lay.addWidget(self.clip_to_fence_cb)
        lay.addStretch()
        return page

    def _build_footer(self) -> QFrame:
        card, lay = _card()
        self.status_label = QLabel("Ready.")
        self.status_label.setObjectName("Status")
        self.status_label.setWordWrap(True)
        lay.addWidget(self.status_label)

        row = QHBoxLayout()
        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        self.progress_bar.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        row.addWidget(self.progress_bar, 1)

        self.cancel_btn = QPushButton("Cancel")
        self.cancel_btn.setObjectName("Danger")
        self.cancel_btn.setEnabled(False)
        self.cancel_btn.clicked.connect(self._cancel_download)
        row.addWidget(self.cancel_btn)

        self.download_btn = QPushButton("⬇  Download, Process && Attach")
        self.download_btn.setObjectName("Success")
        self.download_btn.clicked.connect(self._start_download)
        row.addWidget(self.download_btn)

        self.close_btn = QPushButton("Close")
        self.close_btn.clicked.connect(self.close)
        row.addWidget(self.close_btn)
        lay.addLayout(row)
        return card

    def _wire_dependencies(self):
        """Enable/disable dependent options so the UI reflects what will actually run."""
        def sync(*_):
            contours = self.export_contours_cb.isChecked()
            labels = contours and (self.label_major_cb.isChecked() or self.label_minor_cb.isChecked())
            for w in (self.smooth_contours_cb, self.vdot_preset_combo, self.label_major_cb, self.label_minor_cb,
                      self.remove_old_contours_cb):
                w.setEnabled(contours)
            for row in self.sym_widgets.values():
                for w in row.values():
                    w.setEnabled(contours)
            is_custom = VDOT_CONTOUR_PRESETS.get(self.vdot_preset_combo.currentText(), {}).get("mode") == "custom"
            self.minor_int_spin.setEnabled(contours and is_custom)
            self.major_int_spin.setEnabled(contours and is_custom)
            for w in (self.label_spacing_spin, self.text_height_spin, self.mask_contours_cb):
                w.setEnabled(labels)
            self.halo_padding_spin.setEnabled(labels and self.mask_contours_cb.isChecked())
            crop = self.crop_disk_geotiff_cb.isChecked()
            self.mosaic_dems_cb.setEnabled(crop)
            self.reproject_dem_cb.setEnabled(crop)

        for cb in (self.export_contours_cb, self.label_major_cb, self.label_minor_cb, self.mask_contours_cb,
                   self.crop_disk_geotiff_cb):
            cb.toggled.connect(sync)
        self.vdot_preset_combo.currentIndexChanged.connect(sync)
        self._sync_dependencies = sync
        sync()

    def _set_bbox_state(self, state: str, text: str):
        self.bbox_label.setProperty("state", state)
        self.bbox_label.setText(text)
        _repolish(self.bbox_label)

    def _update_selection_count(self, *_):
        total = self.table.rowCount()
        if total == 0:
            self.selection_count_label.setText("No tiles loaded")
            return
        checked = sum(
            1 for r in range(total)
            if self.table.item(r, 0) is not None and self.table.item(r, 0).checkState() == Qt.Checked
        )
        self.selection_count_label.setText(f"{checked} of {total} tile(s) selected")

    def _open_folder(self):
        folder = self.dir_edit.text().strip()
        if folder and os.path.isdir(folder):
            os.startfile(folder)
        else:
            QMessageBox.information(self, "Folder not found", "The download folder does not exist yet.")

    def _cancel_download(self):
        for w in (self.worker, self.process_worker):
            if w is not None and w.isRunning():
                w.cancel()
                self.cancel_btn.setEnabled(False)
                self.status_label.setText("Cancelling after the current step…")

    def closeEvent(self, event):
        self._save_settings()
        # Stop background threads so they don't outlive the dialog (prevents crashes on close).
        if hasattr(self, "_notify_timer"):
            self._notify_timer.stop()
        for t in ("_fence_pick_timer", "_fence_status_timer"):
            if hasattr(self, t):
                getattr(self, t).stop()
        if getattr(self, "_fence_prompt", None) is not None:
            self._fence_prompt.close()
            self._fence_prompt = None
        self._fence_pick_active = False
        for w in (self.worker, self.process_worker, self.search_worker):
            if w is not None and w.isRunning():
                if hasattr(w, "cancel"):
                    w.cancel()
                w.wait(5000)
        flush_pending_notifications()
        super().closeEvent(event)

    def _on_vdot_preset_changed(self):
        preset_key = self.vdot_preset_combo.currentText()
        cfg = VDOT_CONTOUR_PRESETS.get(preset_key, {})
        mode = cfg.get("mode", "fixed")

        self.minor_int_spin.setValue(cfg.get("minor", 2.0))
        self.major_int_spin.setValue(cfg.get("major", 10.0))

        is_custom = (mode == "custom")
        self.minor_int_spin.setEnabled(is_custom)
        self.major_int_spin.setEnabled(is_custom)
        self.vdot_use_case_label.setText(f"VDOT use case: {cfg.get('desc', '')}")
        if hasattr(self, "_sync_dependencies"):
            self._sync_dependencies()

    def _update_clip_checkbox_state(self, attach_checked: bool):
        self.clip_to_fence_cb.setEnabled(attach_checked)

    def _populate_default_folder(self):
        _, dgn_file, _ = get_active_model_and_uor()
        if dgn_file is not None:
            file_path = str(dgn_file.GetFileName())
            if file_path and os.path.exists(os.path.dirname(file_path)):
                default_dir = os.path.join(os.path.dirname(file_path), "LiDAR_Downloads")
                self.dir_edit.setText(default_dir)
                return
        self.dir_edit.setText(os.path.join(os.path.expanduser("~"), "Downloads", "LiDAR_Downloads"))

    def _toggle_provider_fields(self):
        choice = self.provider_combo.currentText()
        # The product selection now drives both USGS datasets and the VGIN LPC / DEM link.
        self.product_combo.setEnabled(True)
        self.vgin_url_edit.setEnabled("VGIN" in choice or "Both" in choice)

    def _get_selected_epsg(self) -> str:
        text = self.crs_combo.currentText()
        return text.split(" ")[0].strip()

    def _recompute_current_extent(self):
        if self.extent_mode == "Fence":
            self._use_active_fence()
        else:
            self._use_model_extents()

    @safe_slot
    def _use_model_extents(self):
        self.extent_mode = "Model Extents"
        try:
            epsg = self._get_selected_epsg()
            self.bbox_wgs84, method_used, self.active_uor_bounds = get_model_extents_wgs84(epsg)
            min_lon, min_lat, max_lon, max_lat = self.bbox_wgs84
            self._set_bbox_state(
                "model",
                f"WGS84 BBox [{method_used}]   "
                f"Lon [{min_lon:.5f}, {max_lon:.5f}]   Lat [{min_lat:.5f}, {max_lat:.5f}]"
            )
            self.status_label.setText("Spatial extent set to Active Model Extents.")
        except Exception as ex:
            self.bbox_wgs84 = None
            self.active_uor_bounds = None
            self._set_bbox_state("error", f"Model Extent Error: {str(ex)}")

    @safe_slot
    def _use_active_fence(self):
        self.extent_mode = "Fence"
        try:
            epsg = self._get_selected_epsg()
            self.bbox_wgs84, method_used, self.active_uor_bounds = get_fence_extents_wgs84(epsg)
            min_lon, min_lat, max_lon, max_lat = self.bbox_wgs84
            self._set_bbox_state(
                "fence",
                f"WGS84 BBox [{method_used}]   "
                f"Lon [{min_lon:.5f}, {max_lon:.5f}]   Lat [{min_lat:.5f}, {max_lat:.5f}]"
            )
            self.clip_to_fence_cb.setChecked(True)
            self.crop_disk_geotiff_cb.setChecked(True)
            self.crop_disk_pc_cb.setChecked(True)
            self.merge_pc_cb.setChecked(True)
            self.status_label.setText("Spatial extent locked to Active Fence (Crop, Merge, Masked Contours enabled).")
            log_message("Fence Extent Applied", f"WGS84 BBox: {self.bbox_wgs84}")
        except Exception as ex:
            self.bbox_wgs84 = None
            self.active_uor_bounds = None
            self._set_bbox_state("error", f"Fence Error: {str(ex)}")
            QMessageBox.warning(self, "No Active Fence", str(ex))

    # ------------------------------------------------------------ PLACE FENCE
    def _refresh_fence_status(self):
        if self._fence_pick_active:
            state, text = "picking", "✎  Placing fence in MicroStation…"
            hint = "Place the fence in any view — this window returns automatically."
        else:
            is_set, size = get_fence_status()
            if is_set:
                state = "set"
                text = f"●  Fence set{('  •  ' + size) if size else ''}"
                hint = ("In use as the area of interest." if self.extent_mode == "Fence"
                        else "Click 'Use Active Fence' to search with it.")
            else:
                state, text = "none", "○  No fence set"
                hint = ("The fence was removed — place a new one before searching." if self.extent_mode == "Fence"
                        else "Click 'Place Fence' to draw one in MicroStation.")
        if self.fence_status_label.text() != text or self.fence_status_label.property("state") != state:
            self.fence_status_label.setProperty("state", state)
            self.fence_status_label.setText(text)
            _repolish(self.fence_status_label)
        self.fence_hint_label.setText(hint)

    def _make_fence_prompt(self) -> QDialog:
        prompt = QDialog(None, Qt.Tool | Qt.WindowStaysOnTopHint | Qt.FramelessWindowHint)
        prompt.setStyleSheet(build_qss(THEMES[self.theme_mode]))
        outer = QVBoxLayout(prompt)
        outer.setContentsMargins(0, 0, 0, 0)
        frame = QFrame()
        frame.setObjectName("FencePrompt")
        outer.addWidget(frame)
        row = QHBoxLayout(frame)
        row.setContentsMargins(14, 10, 10, 10)
        row.setSpacing(12)
        msg = QLabel("✎  <b>Place a fence</b> in any MicroStation view.<br>"
                     "<span>The VA LiDAR Downloader returns as soon as it is placed.</span>")
        row.addWidget(msg, 1)
        cancel = QPushButton("Cancel")
        cancel.setObjectName("Ghost")
        cancel.setToolTip("Stop waiting for a fence and return to the VA LiDAR Downloader.")
        cancel.clicked.connect(lambda: self._end_fence_pick(placed=False))
        row.addWidget(cancel)
        prompt.adjustSize()
        return prompt

    @safe_slot
    def _place_fence(self, *_):
        if self._fence_pick_active:
            return
        self._fence_pick_before = get_fence_signature()
        self._fence_pick_active = True
        self._fence_pick_deadline = time.time() + 300
        geo = self.frameGeometry()

        self._fence_prompt = self._make_fence_prompt()
        self._fence_prompt.move(geo.center().x() - self._fence_prompt.width() // 2, max(0, geo.top()))
        self._fence_prompt.show()
        self.hide()
        # Queued only — main()'s loop pumps MicroStation input so the user can place the fence.
        PyCadInputQueue.SendKeyin("PLACE FENCE ICON")
        self._fence_pick_timer.start(200)
        self._refresh_fence_status()
        log_message("Place Fence", "Place a fence in any view; the VA LiDAR Downloader returns when it is placed.")

    def _poll_fence_pick(self):
        if not self._fence_pick_active:
            self._fence_pick_timer.stop()
            return
        sig = get_fence_signature()
        if sig is not None and sig != self._fence_pick_before:
            self._end_fence_pick(placed=True)
        elif time.time() > self._fence_pick_deadline:
            self._end_fence_pick(placed=False, timed_out=True)

    def _end_fence_pick(self, placed: bool, timed_out: bool = False):
        if not self._fence_pick_active:
            return
        self._fence_pick_active = False
        self._fence_pick_timer.stop()
        if self._fence_prompt is not None:
            self._fence_prompt.close()
            self._fence_prompt.deleteLater()
            self._fence_prompt = None
        if placed:
            try:
                PyCadInputQueue.SendKeyin("CHOOSE ELEMENT")
            except Exception:
                pass
        self.show()
        self.raise_()
        self.activateWindow()
        if placed:
            self._use_active_fence()
        else:
            self.status_label.setText("Fence placement timed out — no new fence was placed." if timed_out
                                      else "Fence placement cancelled.")
        self._refresh_fence_status()

    def _browse_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Select Output Directory", self.dir_edit.text())
        if folder:
            self.dir_edit.setText(folder)

    def _set_all_checked(self, checked: bool):
        state = Qt.Checked if checked else Qt.Unchecked
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 0)
            if item is not None:
                item.setCheckState(state)

    def _draw_footprints(self, items: list) -> int:
        """Draws labeled index outlines for `items`; returns how many were drawn."""
        epsg = self._get_selected_epsg()
        drawn_count = failed = 0
        for item in items:
            if not item.get("bbox"):
                continue
            try:
                draw_tile_footprint_in_dgn(item["bbox"], item.get("title", ""), epsg)
                drawn_count += 1
            except Exception:
                failed += 1
                report_exception(f"draw_tile_footprint_in_dgn ({item.get('title', '')})")
        if drawn_count > 0:
            log_message(
                f"Drew {drawn_count} LiDAR tile footprint(s)",
                f"Placed on level '{INDEX_LEVEL_NAME}'."
            )
        if failed:
            log_message(
                f"{failed} tile footprint(s) could not be drawn",
                f"See {ERROR_LOG_PATH}",
                OutputMessagePriority.eWarning
            )
        return drawn_count

    @safe_slot
    def _draw_lidar_index(self):
        if not self.queried_items:
            # No results yet: search the current extent, then draw when it finishes.
            self._draw_index_after_search = True
            self._search_tiles()
            if not (self.search_worker is not None and self.search_worker.isRunning()):
                self._draw_index_after_search = False
            return
        removed = remove_elements_on_levels((INDEX_LEVEL_NAME,))
        drawn = self._draw_footprints(self.queried_items)
        msg = f"Drew LiDAR index: {drawn} tile(s) on level {INDEX_LEVEL_NAME}"
        if removed:
            msg += f" (replaced {removed} previous index element(s))"
        self.status_label.setText(msg + ".")

    @safe_slot
    def _search_tiles(self):
        if not self.bbox_wgs84:
            QMessageBox.warning(
                self,
                "Invalid Extent",
                "No valid WGS84 bounding box is set. Click 'Use Active Fence' or 'Use Model Extents' first."
            )
            return

        self.table.setRowCount(0)
        self.queried_items = []
        self._update_selection_count()

        self.status_label.setText(f"Querying LiDAR web services using {self.extent_mode}...")
        self.progress_bar.setRange(0, 0)  # busy indicator
        self.search_btn.setEnabled(False)
        self.download_btn.setEnabled(False)
        self.draw_index_btn.setEnabled(False)

        self.search_worker = SearchWorker(
            self.bbox_wgs84,
            self.provider_combo.currentText(),
            self.product_combo.currentText(),
            self.vgin_url_edit.text().strip()
        )
        self.search_worker.finished_signal.connect(self._on_search_finished)
        self.search_worker.start()

    @safe_slot
    @safe_slot
    def _open_vgin_app(self, *_):
        webbrowser.open(VGIN_LIDAR_APP_URL)
        self.status_label.setText("Opened the VGIN Virginia LiDAR Download Application in your browser.")

    @safe_slot
    def _open_tile_info(self, row: int, _col: int = 0):
        items = getattr(self, "queried_items", []) or []
        if 0 <= row < len(items) and items[row].get("info_url"):
            webbrowser.open(items[row]["info_url"])
            self.status_label.setText(f"Opened project metadata for {items[row]['title']}.")

    def _on_search_finished(self, items: list, warnings: list):
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.search_btn.setEnabled(True)
        self.download_btn.setEnabled(True)
        self.draw_index_btn.setEnabled(True)
        self.queried_items = items

        self.table.blockSignals(True)
        self.table.setRowCount(len(self.queried_items))
        for row, item in enumerate(self.queried_items):
            chk_item = QTableWidgetItem()
            chk_item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            chk_item.setCheckState(Qt.Checked)
            self.table.setItem(row, 0, chk_item)

            self.table.setItem(row, 1, QTableWidgetItem(item["source"]))
            title_item = QTableWidgetItem(item["title"])
            tip = [t for t in (item.get("project", ""), item.get("url", "")) if t]
            if item.get("info_url"):
                tip.append(f"Project metadata (double-click): {item['info_url']}")
            title_item.setToolTip("\n".join(tip))
            self.table.setItem(row, 2, title_item)
            self.table.setItem(row, 3, QTableWidgetItem(str(item["date"])))
            self.table.setItem(row, 4, QTableWidgetItem(item["format"]))
            self.table.setItem(row, 5, QTableWidgetItem(item["size"]))
        self.table.blockSignals(False)
        self._update_selection_count()

        msg = f"Found {len(self.queried_items)} intersecting LiDAR tile(s) using {self.extent_mode}."
        if warnings:
            msg += " (Some service warnings occurred — check Message Center.)"
            for w in warnings:
                log_message("LiDAR Query Warning", w, OutputMessagePriority.eWarning)

        self.status_label.setText(msg)
        log_message("LiDAR Search Complete", msg)

        if getattr(self, "_draw_index_after_search", False):
            self._draw_index_after_search = False
            if self.queried_items:
                self._draw_lidar_index()

    @safe_slot
    def _start_download(self):
        selected_items = []
        for row in range(self.table.rowCount()):
            if self.table.item(row, 0).checkState() == Qt.Checked:
                selected_items.append(self.queried_items[row])

        if not selected_items:
            QMessageBox.information(self, "No Tiles Selected", "Please check at least one tile to download.")
            return

        out_dir = self.dir_edit.text().strip()
        if not out_dir:
            QMessageBox.warning(self, "Missing Folder", "Please specify an output folder.")
            return
        if self.export_contours_cb.isChecked():
            problems = self._symbology_problems()
            if problems:
                self.tabs.setCurrentIndex(1)
                QMessageBox.warning(self, "Contour Symbology", "Please fix the contour symbology:\n\n" + "\n".join(problems))
                return
        self._save_settings()

        if self.draw_footprints_cb.isChecked():
            self._draw_footprints(selected_items)

        self._set_busy(True)
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)

        self.worker = DownloadWorker(selected_items, out_dir)
        self.worker.progress_signal.connect(self._on_download_progress)
        self.worker.finished_signal.connect(self._on_download_finished)
        self.worker.start()

    @safe_slot
    def _on_download_progress(self, pct: int, message: str):
        if pct < 0:
            self.progress_bar.setRange(0, 0)
        else:
            if self.progress_bar.maximum() == 0:
                self.progress_bar.setRange(0, 100)
            self.progress_bar.setValue(pct)
        self.status_label.setText(message)

    def _set_busy(self, busy: bool):
        self.download_btn.setEnabled(not busy)
        self.search_btn.setEnabled(not busy)
        self.draw_index_btn.setEnabled(not busy)
        self.fence_btn.setEnabled(not busy)
        self.place_fence_btn.setEnabled(not busy)
        self.model_ext_btn.setEnabled(not busy)
        self.crs_combo.setEnabled(not busy)
        self.cancel_btn.setEnabled(busy)

    @safe_slot
    def _on_download_finished(self, downloaded_files: list, errors: list):
        """Stage 2: heavy disk processing runs in ProcessWorker so MicroStation never freezes."""
        target_uor_bounds = self.active_uor_bounds
        target_wgs84_bbox = self.bbox_wgs84
        target_epsg = self._get_selected_epsg()

        # Only refresh from the live fence when the user chose Fence mode.
        if self.extent_mode == "Fence":
            try:
                live_fence_range = get_active_fence_uor_range()
                target_uor_bounds = (live_fence_range.low, live_fence_range.high)
                target_wgs84_bbox, _ = uor_range_to_wgs84(live_fence_range.low, live_fence_range.high, target_epsg)
            except Exception:
                pass

        cancelled = self.worker is not None and getattr(self.worker, "_is_cancelled", False)
        trace(f"Download finished: files={downloaded_files} errors={errors} cancelled={cancelled} "
              f"extent_mode={self.extent_mode} bbox={target_wgs84_bbox} epsg={target_epsg}")
        self._run_context = {
            "downloaded": downloaded_files, "errors": list(errors),
            "uor_bounds": target_uor_bounds, "epsg": target_epsg,
        }
        if cancelled or not downloaded_files:
            self._finish_workflow({"dem_files": [], "pc_files": [], "contour_jobs": [], "cancelled": cancelled})
            return

        preset_cfg = VDOT_CONTOUR_PRESETS.get(self.vdot_preset_combo.currentText(), {})
        options = {
            "bbox": target_wgs84_bbox,
            "epsg": target_epsg,
            "out_dir": self.dir_edit.text().strip(),
            "process_dems": self.crop_disk_geotiff_cb.isChecked(),
            "mosaic": self.mosaic_dems_cb.isChecked(),
            "reproject_dem": self.reproject_dem_cb.isChecked(),
            "convert_z": self.convert_z_feet_cb.isChecked(),
            "contours": self.export_contours_cb.isChecked(),
            "smooth": self.smooth_contours_cb.isChecked(),
            "auto_interval": preset_cfg.get("mode") == "auto",
            "minor": float(self.minor_int_spin.value()),
            "major": float(self.major_int_spin.value()),
            "crop_pc": self.crop_disk_pc_cb.isChecked(),
            "merge_pc": self.merge_pc_cb.isChecked(),
            "ground_only": self.ground_only_cb.isChecked(),
            "reproject_pc": self.reproject_pc_cb.isChecked(),
        }

        self.cancel_btn.setEnabled(True)
        self.process_worker = ProcessWorker([fp for fp, _ in downloaded_files], options)
        self.process_worker.progress_signal.connect(self._on_download_progress)
        self.process_worker.finished_signal.connect(self._finish_workflow)
        self.process_worker.start()

    @safe_slot
    def _finish_workflow(self, result: dict):
        """Stage 3 (main thread): write contours, attach and clip in the DGN, then summarize."""
        ctx = self._run_context
        errors = ctx.get("errors", []) + result.get("errors", [])
        target_epsg = ctx.get("epsg", self._get_selected_epsg())
        target_uor_bounds = ctx.get("uor_bounds")
        cancelled = result.get("cancelled", False)
        flush_pending_notifications()

        total_major = total_minor = total_labels = 0
        applied_vdot_label = ""
        pc_attached = raster_attached = pc_clipped = raster_clipped = 0
        pods_to_convert = []

        try:
            if not cancelled:
                jobs = result.get("contour_jobs", [])
                # Only clear old contours when new ones are about to replace them.
                if jobs and self.remove_old_contours_cb.isChecked():
                    self.status_label.setText("Removing previous LiDAR contours & labels...")
                    QApplication.processEvents()
                    removed = remove_previous_contours_from_dgn(self._contour_symbology())
                    if removed:
                        log_message("Removed previous contours",
                                    f"Deleted {removed} element(s) from the contour levels.")
                for i, job in enumerate(jobs):
                    applied_vdot_label = job["label"]
                    if job.get("auto"):
                        self.minor_int_spin.setValue(job["minor"])
                        self.major_int_spin.setValue(job["major"])
                    self.progress_bar.setRange(0, 0)
                    self.status_label.setText(
                        f"Writing contours & masked labels into DGN ({i + 1}/{len(jobs)}): {applied_vdot_label}"
                    )
                    QApplication.processEvents()
                    maj, mnr, lbl = write_contours_into_dgn(
                        job["polylines"],
                        minor_interval=job["minor"],
                        major_interval=job["major"],
                        target_epsg=target_epsg,
                        label_major_contours=self.label_major_cb.isChecked(),
                        label_spacing_ft=float(self.label_spacing_spin.value()),
                        text_height_ft=float(self.text_height_spin.value()),
                        mask_and_break_lines=self.mask_contours_cb.isChecked(),
                        halo_padding_ft=float(self.halo_padding_spin.value()),
                        symbology=self._contour_symbology(),
                        label_minor_contours=self.label_minor_cb.isChecked()
                    )
                    total_major += maj
                    total_minor += mnr
                    total_labels += lbl

                trace(f"Finish: auto_attach={self.auto_attach_cb.isChecked()} pc_files={result.get('pc_files')}")
                if self.auto_attach_cb.isChecked():
                    self.status_label.setText("Attaching point cloud(s) & DEM(s) to the active DGN...")
                    QApplication.processEvents()
                    existing_pc_ids = get_point_cloud_element_ids()
                    for pc_file in result.get("pc_files", []):
                        if needs_pod_conversion(pc_file):
                            trace(f"Needs POD conversion: {pc_file}")
                            pods_to_convert.append(pc_file)
                            continue
                        try:
                            if attach_point_cloud_to_dgn(pc_file):
                                pc_attached += 1
                        except Exception as ex:
                            report_exception(f"attach_point_cloud_to_dgn ({os.path.basename(pc_file)})")
                            errors.append(f"Point cloud attach failed ({os.path.basename(pc_file)}): {ex}")
                    for dem_file in result.get("dem_files", []):
                        try:
                            if attach_raster_dem_to_dgn(dem_file):
                                raster_attached += 1
                        except Exception as ex:
                            report_exception(f"attach_raster_dem_to_dgn ({os.path.basename(dem_file)})")
                            errors.append(f"DEM attach failed ({os.path.basename(dem_file)}): {ex}")

                    if (pc_attached or raster_attached) and self.clip_to_fence_cb.isChecked() and target_uor_bounds:
                        self.status_label.setText("Applying MicroStation DGN boundary clip...")
                        QApplication.processEvents()
                        clip_pts, clip_elem_id = build_fence_clip_polygon_and_shape(target_uor_bounds)
                        if pc_attached:
                            pc_clipped = clip_point_clouds_to_uor_box(target_uor_bounds, clip_pts, existing_pc_ids)
                        if raster_attached:
                            raster_clipped = clip_rasters_to_uor_box(target_uor_bounds, clip_pts, clip_elem_id)
        except Exception as ex:
            report_exception("_finish_workflow DGN write/attach")
            errors.append(f"DGN write/attach error: {ex}")
        finally:
            self.progress_bar.setRange(0, 100)
            self.progress_bar.setValue(100)
            self._set_busy(False)
            self.cancel_btn.setEnabled(False)

        n_files = len(ctx.get("downloaded", []))
        if cancelled:
            summary = f"Cancelled. {n_files} file(s) were downloaded before cancelling."
        else:
            summary = (
                f"Downloaded {n_files} file(s) | "
                f"Attached: {pc_attached} PC ({pc_clipped} clipped), {raster_attached} DEM ({raster_clipped} clipped) | "
                f"VDOT Contours: {total_major} Major Segments, {total_minor} Minor | "
                f"Labels: {total_labels}."
            )
            if applied_vdot_label:
                summary += f" [{applied_vdot_label}]"
        if pods_to_convert:
            summary += (f" | {len(pods_to_convert)} point cloud(s) need POD conversion: "
                        "this tool will close and MicroStation's Convert dialog will open.")
        if errors:
            summary += f" ({len(errors)} issue(s))."
            for err in errors:
                log_message("LiDAR Workflow Error", err, OutputMessagePriority.eError)

        self.status_label.setText(summary)
        log_message("LiDAR Workflow Complete", summary)

        QMessageBox.information(
            self,
            "Workflow Cancelled" if cancelled else "Workflow Complete",
            f"{summary}\n\n" + ("\n".join(errors[:5]) if errors else
                                "All selected tiles, contours and masked elevation labels processed successfully.")
        )

        trace(f"Summary: {summary} | pods_to_convert={pods_to_convert}")
        if pods_to_convert:
            # POD conversion must run in MicroStation's own loop, not nested inside this Python/Qt
            # loop (that hung MicroStation). Close the tool, then queue the Convert key-ins;
            # main() exits without pumping them, so MicroStation runs them after the macro ends.
            self.close()
            for pc_file in pods_to_convert:
                ok = launch_pod_convert_dialog(pc_file)
                trace(f"Convert dialog key-in queued ({ok}): {pc_file}")


# ==============================================================================
# MAIN ENTRY POINT FOR MICROSTATION PYTHON MANAGER
# ==============================================================================

_dialog_instance = None

def main():
    global _dialog_instance
    install_crash_guard()
    app = QApplication.instance()
    if app is None:
        app = QApplication(sys.argv if getattr(sys, "argv", None) else ["VA_LiDAR_Downloader"])

    _dialog_instance = VirginiaLidarDownloaderDialog()
    _dialog_instance.show()

    # Keep the Qt event loop responsive inside MicroStation
    # Throttled so the loop no longer pins a CPU core while the dialog is idle.
    while True:
        app.processEvents()
        # The dialog is hidden on purpose while the user places a fence; keep pumping until it returns.
        if not _dialog_instance.isVisible() and not getattr(_dialog_instance, "_fence_pick_active", False):
            break
        PyCadInputQueue.PythonMainLoop()
        time.sleep(0.01)
    trace("Dialog closed; returning control to MicroStation.")


if __name__ == "__main__":
    main()
