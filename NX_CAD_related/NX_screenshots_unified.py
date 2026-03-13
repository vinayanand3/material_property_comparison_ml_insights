# nx_screenshots_v5.py — NX 2306+
# Author: Vinay Bhaskarla (updated with reliability fixes)
#
# Fixes in this version:
# - Verify that an image file is actually written after each capture method,
#   otherwise fall through to the next method.
# - StudioImageCaptureBuilder now receives [width, height] in that order.
# - Combined-capture subtree handling fixed (apply per target).
# - Option to write beside the Work Part (USE_WORK_PART_DIR).
# - Clear log of resolved output directory.
# - Optional: maximize NX window for Gateway capture, and one-time UF test image.
import os
import csv
import json
import shutil
import time
import traceback
import re
from datetime import datetime
from pathlib import Path
from typing import Optional
import NXOpen

# ------------------------ Configuration ------------------------
BASE_DIR = Path(__file__).resolve().parent
CWD = BASE_DIR
CSV_PATH = CWD / "parts.csv"
# Default: write beside the journal file (original behavior)
OUTPUT_DIR = CWD / "NX screenshots"
STRUCTURED_OUTPUT_DIR = CWD / "NX screenshots structured"
STRUCTURED_EXPORT_ENABLED = True
STRUCTURED_ONLY_EXPORT = False
# Optional: write beside the Work Part instead (recommended to avoid __file__ surprises)
USE_WORK_PART_DIR = False  # set True to write where the .prt resides
SUMMARY_CSV = CWD / "nx_screenshot_summary.csv"
CSV_PN_COLUMN = "Part Identifier"
ATTRIBUTE_NAMES = [
    "Part Identifier", "PartIdentifier", "Part ID", "PartNumber", "Part_Number"
]
CASE_SENSITIVE_VALUE = False
NORMALIZE_WHITESPACE = True
IMG_WIDTH, IMG_HEIGHT = 1920, 1080
ORIENT_TO_ISO = True
FORCE_SHADED_WITH_EDGES = False
ISOLATE_ENTIRE_SUBTREE = False
ACTIVE_ARRANGEMENT_NAME = None
FALLBACK_NAME_CONTAINS = True
# If some environments require visible window for Gateway capture,
# temporarily set this to True for testing.
MAXIMIZE_NX_WINDOW_FOR_GATEWAY = False
LOG_TO_FILE = True
LOG_PATH = r"C:\Temp\nx_screenshots.log"
VERBOSE_DEBUG = True
SLEEP_AFTER_FIT_SEC = 0.15
SLEEP_AFTER_VISIBILITY_SEC = 0.10

# ------------------------ Profile configuration ------------------------
PROFILE_PRESETS = {
    "component": {
        "always_show_identifier": "",
        "always_show_include_subtree": False,
        "use_extra_underscore_if_no_slash": False,
        "single_capture_kind": "side",
        "default_single_target": "LH",
    },
    "vehicle": {
        "always_show_identifier": "4660_DIT_P42S_SUBASM",
        "always_show_include_subtree": True,
        "use_extra_underscore_if_no_slash": True,
        "single_capture_kind": "iso",
        "default_single_target": "LH",
    },
}

# Active settings are populated at runtime by main(profile_name=..., overrides=...)
ALWAYS_SHOW_IDENTIFIER = ""
ALWAYS_SHOW_INCLUDE_SUBTREE = False
USE_EXTRA_UNDERSCORE_IF_NO_SLASH = False
SINGLE_CAPTURE_KIND = "side"
DEFAULT_SINGLE_TARGET = "LH"

ACTIVE_OUTPUT_DIR = OUTPUT_DIR
ACTIVE_STRUCTURED_OUTPUT_DIR = STRUCTURED_OUTPUT_DIR
ACTIVE_SUMMARY_CSV = SUMMARY_CSV

# Optional: write a one-off environment test image via UF at start
WRITE_ENV_TEST_ON_START = False

# ------------------------ Logging helpers ------------------------
_lw, _fh = None, None
def _now(): return datetime.now().strftime("%H:%M:%S")
def log_open(session):
    global _lw, _fh
    try:
        _lw = session.ListingWindow
        _lw.Open()
    except Exception:
        _lw = None
    if LOG_TO_FILE:
        try:
            os.makedirs(os.path.dirname(LOG_PATH), exist_ok=True)
            _fh = open(LOG_PATH, "a", encoding="utf-8")
        except Exception:
            _fh = None
    log(f"\n=== NX Screenshots Run {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ===")

def log(msg):
    line = f"{_now()} {msg}"
    if _lw:
        try: _lw.WriteLine(line)
        except Exception: pass
    if _fh:
        try:
            _fh.write(line + "\n")
            _fh.flush()
        except Exception:
            pass

def log_close():
    if _fh:
        try:
            _fh.flush()
            _fh.close()
        except Exception:
            pass

# ------------------------ Utilities ------------------------
def ensure_dir(path: Path):
    try:
        os.makedirs(path, exist_ok=True)
        test = path / "~tmp"
        with open(test, "w", encoding="utf-8") as f:
            f.write("ok")
        test.unlink()
        return True, ""
    except Exception as e:
        return False, str(e)

def read_part_numbers(csv_path: Path, col_name_ci: str):
    with open(csv_path, "r", newline="", encoding="utf-8-sig") as f:
        rdr = csv.DictReader(f)
        if not rdr.fieldnames:
            raise RuntimeError("CSV has no header.")
        lut = {(h or "").strip().lower(): h for h in rdr.fieldnames}
        key = (col_name_ci or "").strip().lower()
        if key not in lut:
            raise RuntimeError(
                f"CSV missing required column '{col_name_ci}'. Found: {', '.join(rdr.fieldnames)}"
            )
        col = lut[key]
        vals = []
        for row in rdr:
            v = (row.get(col) or "").strip()
            if v:
                vals.append(v)
        return vals

def norm(s: str):
    if s is None:
        return None
    out = s.strip()
    if NORMALIZE_WHITESPACE:
        out = " ".join(out.split())
    if not CASE_SENSITIVE_VALUE:
        out = out.lower()
    return out

def safe_filename(name: str) -> str:
    # Replace anything not alnum, dot, underscore, dash with underscore
    value = re.sub(r'[^A-Za-z0-9._\-]+', '_', name).strip('_')
    return value or "untitled"

# --- NEW helper for your naming rule ---
def safe_filename_with_extra_underscore_if_no_slash(original: str) -> str:
    value = safe_filename(original)
    if '/' not in original:
        value = value.replace('_', '__', 1)
    return value


def safe_filename_for_capture(original: str) -> str:
    if USE_EXTRA_UNDERSCORE_IF_NO_SLASH:
        return safe_filename_with_extra_underscore_if_no_slash(original)
    return safe_filename(original)

def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem, suf = path.stem, path.suffix
    k = 1
    while True:
        p = path.with_name(f"{stem}_{k}{suf}")
        if not p.exists():
            return p
        k += 1

def row_key_for_structured(row: str) -> str:
    return safe_filename(row)

def slot_name_for_expanded(expanded: list[str], idx: int, default_single_target: str = "LH") -> str:
    if len(expanded) == 2 and expanded[0] != expanded[1]:
        return "RH" if idx == 0 else "LH"
    if SINGLE_CAPTURE_KIND == "iso":
        return "ISO"
    return default_single_target


def capture_kind_for_expanded(expanded: list[str]) -> str:
    if len(expanded) == 1 and SINGLE_CAPTURE_KIND == "iso":
        return "iso_context"
    return "side_component"


def _apply_profile(profile_name: str = "component", overrides: Optional[dict] = None):
    profile = dict(PROFILE_PRESETS.get(profile_name, PROFILE_PRESETS["component"]))
    if overrides:
        for key, value in overrides.items():
            if value is not None:
                profile[key] = value

    global ALWAYS_SHOW_IDENTIFIER
    global ALWAYS_SHOW_INCLUDE_SUBTREE
    global USE_EXTRA_UNDERSCORE_IF_NO_SLASH
    global SINGLE_CAPTURE_KIND
    global DEFAULT_SINGLE_TARGET
    global ACTIVE_OUTPUT_DIR
    global ACTIVE_STRUCTURED_OUTPUT_DIR
    global ACTIVE_SUMMARY_CSV
    global STRUCTURED_ONLY_EXPORT

    ALWAYS_SHOW_IDENTIFIER = str(profile.get("always_show_identifier", "") or "")
    ALWAYS_SHOW_INCLUDE_SUBTREE = bool(profile.get("always_show_include_subtree", False))
    USE_EXTRA_UNDERSCORE_IF_NO_SLASH = bool(profile.get("use_extra_underscore_if_no_slash", False))
    SINGLE_CAPTURE_KIND = str(profile.get("single_capture_kind", "side") or "side")
    DEFAULT_SINGLE_TARGET = str(profile.get("default_single_target", "LH") or "LH")
    STRUCTURED_ONLY_EXPORT = bool(profile.get("structured_only_export", False))
    ACTIVE_OUTPUT_DIR = Path(str(profile.get("output_dir") or OUTPUT_DIR))
    ACTIVE_STRUCTURED_OUTPUT_DIR = Path(str(profile.get("structured_output_dir") or STRUCTURED_OUTPUT_DIR))
    ACTIVE_SUMMARY_CSV = Path(str(profile.get("summary_csv") or SUMMARY_CSV))

def _load_manifest(manifest_path: Path) -> dict:
    if not manifest_path.exists():
        return {"slots": {}}
    try:
        with open(manifest_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            data.setdefault("slots", {})
            return data
    except Exception:
        pass
    return {"slots": {}}


def _structured_row_dir(source_row: str) -> Path:
    return ACTIVE_STRUCTURED_OUTPUT_DIR / row_key_for_structured(source_row)


def build_capture_path(source_row: str, slot: str, fallback_name: str) -> Path:
    if STRUCTURED_ONLY_EXPORT:
        row_dir = _structured_row_dir(source_row)
        row_dir.mkdir(parents=True, exist_ok=True)
        return row_dir / f"{slot}.png"
    return ACTIVE_OUTPUT_DIR / fallback_name

def mirror_structured_capture(base_dir: Path, source_row: str, slot: str, src_png: Path,
                              capture_method: str, part_identifier: str,
                              capture_kind: str = ""):
    if not STRUCTURED_EXPORT_ENABLED or not src_png or not src_png.exists():
        return
    try:
        row_dir = base_dir / row_key_for_structured(source_row)
        row_dir.mkdir(parents=True, exist_ok=True)
        dest = row_dir / f"{slot}{src_png.suffix.lower()}"
        if src_png.resolve() != dest.resolve():
            shutil.copy2(src_png, dest)

        manifest_path = row_dir / "manifest.json"
        manifest = _load_manifest(manifest_path)
        manifest["source_row"] = source_row
        manifest["row_key"] = row_dir.name
        manifest["updated_at"] = datetime.now().isoformat(timespec="seconds")
        manifest["slots"][slot] = {
            "file": dest.name,
            "part_identifier": part_identifier,
            "capture_method": capture_method,
            "capture_kind": capture_kind or "unspecified",
            "source_file": src_png.name,
        }
        with open(manifest_path, "w", encoding="utf-8") as f:
            json.dump(manifest, f, indent=2)
        log(f"Mirrored structured export: {dest}")
    except Exception as e:
        log(f"WARNING: Structured export mirror failed for slot {slot}: {e}")

def collect_all_components(root):
    stack = [root]
    out = []
    while stack:
        c = stack.pop()
        out.append(c)
        for ch in c.GetChildren():
            stack.append(ch)
    return out

def get_display_name(comp) -> str:
    nm = (getattr(comp, "DisplayName", None) or getattr(comp, "Name", None) or "").strip()
    try:
        partname = comp.Prototype.Leaf if comp.Prototype else ""
    except Exception:
        partname = ""
    if partname and partname != nm:
        return f"{nm} [{partname}]"
    return nm or partname

def get_blank_state_safe(obj):
    try:
        val = getattr(obj, "IsBlanked", None)
        if callable(val):
            return bool(val())
        elif isinstance(val, bool):
            return val
    except Exception:
        pass
    return None

def set_blank_state_safe(obj, want_blanked: bool):
    try:
        if want_blanked:
            obj.Blank()
        else:
            obj.Unblank()
        return True
    except Exception:
        return False

# Attribute retrieval
def attr_get_any(obj, name_wanted: str):
    import NXOpen
    try:
        enum_type = NXOpen.NXObject.AttributeType
    except AttributeError:
        enum_type = getattr(NXOpen, "NXObjectAttributeType", None)
    def _has(label): return hasattr(enum_type, label) if enum_type else False
    # Strings
    try:
        if enum_type and _has("String"):
            if obj.HasUserAttribute(name_wanted, getattr(enum_type, "String"), -1):
                return True, obj.GetUserAttributeAsString(name_wanted, -1)
    except Exception:
        pass
    # Numbers
    for label in ["Real", "Number", "Integer"]:
        try:
            if enum_type and _has(label):
                typ = getattr(enum_type, label)
                if obj.HasUserAttribute(name_wanted, typ, -1):
                    try:
                        v = obj.GetUserAttributeAsNumber(name_wanted, -1)
                    except Exception:
                        try:
                            v = obj.GetUserAttributeAsInteger(name_wanted, -1)
                        except Exception:
                            continue
                    return True, str(v)
        except Exception:
            pass
    # Logical
    try:
        if enum_type and _has("Logical"):
            if obj.HasUserAttribute(name_wanted, getattr(enum_type, "Logical"), -1):
                v = obj.GetUserAttributeAsLogical(name_wanted, -1)
                return True, str(v)
    except Exception:
        pass
    return False, ""

def component_matches(comp, pn_norm: str):
    # Occurrence attributes
    for title in ATTRIBUTE_NAMES:
        found, val = attr_get_any(comp, title)
        if found and norm(val) == pn_norm:
            if VERBOSE_DEBUG:
                log(f" - match on OCCURRENCE attr [{title}] value='{val}'")
            return True
    # Prototype attributes
    try:
        proto = comp.Prototype
        import NXOpen
        if isinstance(proto, NXOpen.Part):
            for title in ATTRIBUTE_NAMES:
                found, val = attr_get_any(proto, title)
                if found and norm(val) == pn_norm:
                    if VERBOSE_DEBUG:
                        log(f" - match on PROTOTYPE attr [{title}] value='{val}'")
                    return True
    except Exception:
        pass
    # Fallback: name contains
    if FALLBACK_NAME_CONTAINS:
        nm = (getattr(comp, "DisplayName", None) or getattr(comp, "Name", None) or "").strip()
        try:
            partname = comp.Prototype.Leaf if comp.Prototype else ""
        except Exception:
            partname = ""
        if pn_norm and ((pn_norm in norm(nm)) or (pn_norm in norm(partname))):
            if VERBOSE_DEBUG:
                log(f" - fallback name contains: comp='{nm}', part='{partname}'")
            return True
    return False

def find_component_by_identifier(comps, identifier: str):
    """Return the first component that matches 'identifier' using component_matches rules."""
    pn_n = norm(identifier)
    for c in comps:
        if component_matches(c, pn_n):
            return c
    return None

# -------- Shorthand expansion: "BASE/SUFFIX rest..." -> ["BASE rest...", "BASE' rest..."]
# Rule: BASE must end with digits; SUFFIX must be digits. We produce two identifiers:
# 1) collapse to BASE (drop "/SUFFIX")
# 2) replace the last len(SUFFIX) digits of BASE with SUFFIX.
# Examples:
# "74332/3 6RR0A" -> ["74332 6RR0A", "74333 6RR0A"]
# "751B0/1 6RR0A" -> ["751B0 6RR0A", "751B1 6RR0A"]
# "76452/8 6RR0A" -> ["76452 6RR0A", "76458 6RR0A"]
SHORTHAND_REGEX = re.compile(
    r'(?P<base>\b[A-Za-z0-9]*?(?P<digits>\d+))\s*/\s*(?P<suffix>\d+)\b'
)

def expand_prefix_suffix_shorthand(s: str) -> list[str]:
    """
    Returns a list of expanded identifiers.
    If no shorthand is found, returns [s] unchanged.
    If shorthand is found but BASE lacks enough trailing digits to replace,
    returns [s] unchanged (conservative fallback).
    Note: Only expands the first occurrence in the string.
    """
    m = SHORTHAND_REGEX.search(s)
    if not m:
        return [s]
    base = m.group('base')  # entire BASE (alphanum, ends with digits)
    digits = m.group('digits')  # trailing digits within BASE
    suffix = m.group('suffix')  # digits after slash
    k = len(suffix)
    if len(digits) < k:
        return [s]  # not enough trailing digits to replace
    replaced_base = base[:-k] + suffix
    pre = s[:m.start()]  # text before BASE/SUFFIX
    post = s[m.end():]   # text after SUFFIX
    out1 = (pre + base + post).strip()
    out2 = (pre + replaced_base + post).strip()
    results = []
    if out1:
        results.append(out1)
    if out2 and out2 != out1:
        results.append(out2)
    return results or [s]

# ------------------------ Capture helpers ------------------------
def _file_written(path: Path) -> bool:
    try:
        return path.is_file() and path.stat().st_size > 0
    except Exception:
        return False
def _capture_with_studio_builder(session, work_part, out_path, width, height):
    import NXOpen
    StudioNS = getattr(NXOpen, "Display", None)
    if StudioNS is None or not hasattr(StudioNS, "StudioImageCaptureBuilder"):
        return False
    img = None
    try:
        try:
            img = StudioNS.StudioImageCaptureBuilder(work_part)
        except Exception:
            try:
                img = session.DisplayManager.CreateStudioImageCaptureBuilder()
            except Exception:
                return False
        # Units and size (width, height)
        try:
            img.UnitsEnum = StudioNS.StudioImageCaptureBuilder.UnitsEnumType.UnitsEnumTypePixels
        except Exception:
            pass
        try:
            if hasattr(img, "SetImageDimensionsInteger"):
                img.SetImageDimensionsInteger([int(width), int(height)])  # <-- FIXED order
            elif hasattr(img, "SetImageDimensionsDouble"):
                img.SetImageDimensionsDouble([float(width), float(height)])
        except Exception:
            pass
        try:
            if hasattr(img, "SetDrawingSizeEnum"):
                img.SetDrawingSizeEnum(
                    StudioNS.StudioImageCaptureBuilder.DrawingSizeEnumType.DrawingSizeEnumTypeCustom
                )
        except Exception:
            pass
        # Output file
        if hasattr(img, "ImageFile"):
            img.ImageFile = str(out_path)
        elif hasattr(img, "SetImageFile"):
            img.SetImageFile(str(out_path))
        img.Commit()
        try: img.Destroy()
        except Exception: pass
        return True
    except Exception as e:
        log(f" !! StudioImageCaptureBuilder failed: {e}")
        if img:
            try: img.Destroy()
            except Exception: pass
        return False

def _maybe_maximize_window():
    if not MAXIMIZE_NX_WINDOW_FOR_GATEWAY:
        return
    try:
        ui = NXOpen.UI.GetUI()
        mw = getattr(ui, "MainWindow", None)
        if mw and hasattr(mw, "Maximize"):
            mw.Maximize()
            log("Maximized NX main window for Gateway capture.")
    except Exception:
        pass

def _capture_with_gateway_builder(session, out_path):
    import NXOpen
    theUI = NXOpen.UI.GetUI()
    try:
        img = theUI.CreateImageExportBuilder()
    except Exception as e:
        log(f" !! UI.CreateImageExportBuilder() failed: {e}")
        return False
    try:
        try:
            img.RegionMode = False
        except Exception:
            pass
        gw = getattr(NXOpen, "Gateway", None)
        if gw and hasattr(gw, "ImageExportBuilder"):
            try:
                img.FileFormat = gw.ImageExportBuilder.FileFormats.Png
            except Exception:
                try:
                    img.SetFormat(gw.ImageExportBuilder.FileFormats.Png)
                except Exception:
                    pass
            try:
                img.BackgroundOption = gw.ImageExportBuilder.BackgroundOptions.Original
            except Exception:
                pass
            try:
                img.FileName = str(out_path)
            except Exception:
                try:
                    img.SetFile(str(out_path))
                except Exception:
                    pass
        _maybe_maximize_window()
        img.Commit()
        try: img.Destroy()
        except Exception: pass
        return True
    except Exception as e:
        log(f" !! Gateway ImageExportBuilder failed: {e}")
        try: img.Destroy()
        except Exception: pass
        return False

def _capture_with_uf_disp(session, out_path):
    import NXOpen
    try:
        uf = NXOpen.UF.UFSession.GetUFSession()
    except Exception as e:
        log(f" !! UFSession not available: {e}")
        return False
    try:
        fmt = NXOpen.UF.UFDisp.ImageFormat.Png
        try:
            bg = NXOpen.UF.UFDisp.BackgroundColor.Original
        except Exception:
            bg = NXOpen.UF.UFDisp.BackgroundColor.White
        uf.Disp.CreateImage(str(out_path), fmt, bg)
        return True
    except Exception as e:
        log(f" !! UF_DISP CreateImage failed: {e}")
        log(traceback.format_exc())
        return False
def fit_and_capture(session, work_part, file_path: Path, w, h):
    try:
        work_part.ModelingViews.WorkView.Fit()
    except Exception:
        pass
    time.sleep(SLEEP_AFTER_FIT_SEC)
    if _capture_with_studio_builder(session, work_part, file_path, w, h):
        if _file_written(file_path):
            log(f" -> Image written (StudioCapture): {file_path}")
            return True, "Studio"
        else:
            log(" !! StudioCapture reported success but file not found; trying Gateway...")
    if _capture_with_gateway_builder(session, file_path):
        if _file_written(file_path):
            log(f" -> Image written (Gateway): {file_path}")
            return True, "Gateway"
        else:
            log(" !! Gateway reported success but file not found; trying UF_DISP...")
    if _capture_with_uf_disp(session, file_path):
        if _file_written(file_path):
            log(f" -> Image written (UF_DISP): {file_path}")
            return True, "UF_DISP"
        else:
            log(" !! UF_DISP reported success but file not found.")
    log(" !! Image export failed via Studio, Gateway, and UF paths.")
    return False, "None"

# ------------------------ Isolation with original-state restore ------------------------
def snapshot_blank_states(comps):
    snap = []
    for c in comps:
        try:
            snap.append((c, get_blank_state_safe(c)))
        except Exception:
            snap.append((c, None))
    return snap

def restore_blank_states(snapshot):
    for c, prev in snapshot:
        if prev is None:
            try: c.Unblank()
            except Exception: pass
        else:
            try: set_blank_state_safe(c, prev)
            except Exception: pass

# helper to unblank a component and optionally its subtree
def unblank_component_and_optionally_subtree(comp, include_subtree: bool):
    try:
        comp.Unblank()
    except Exception:
        pass
    if include_subtree:
        stk = list(comp.GetChildren())
        while stk:
            ch = stk.pop()
            try: ch.Unblank()
            except Exception: pass
            for g in ch.GetChildren():
                stk.append(g)

# isolate and capture a SINGLE target (+ optional reference)
def isolate_and_capture(session, work_part, root, target, out_png: Path, w, h,
                        ref_comp=None, ref_include_subtree=False):
    comps_all = collect_all_components(root)
    snap = snapshot_blank_states(comps_all)
    try:
        # Blank everything
        for c in comps_all:
            try: c.Blank()
            except Exception: pass
        # Unblank target (+ control subtree)
        try: target.Unblank()
        except Exception: pass
        if not ISOLATE_ENTIRE_SUBTREE:
            for ch in target.GetChildren():
                try: ch.Blank()
                except Exception: pass
        else:
            stk = list(target.GetChildren())
            while stk:
                ch = stk.pop()
                try: ch.Unblank()
                except Exception: pass
                for g in ch.GetChildren():
                    stk.append(g)
        # Also unblank reference component
        if ref_comp is not None and (ref_comp is not target):
            unblank_component_and_optionally_subtree(ref_comp, ref_include_subtree)
        time.sleep(SLEEP_AFTER_VISIBILITY_SEC)
        ok, method = fit_and_capture(session, work_part, out_png, w, h)
        return ok, method, ""
    except Exception as e:
        return False, "Exception", str(e)
    finally:
        try:
            restore_blank_states(snap)
        except Exception:
            # last-resort unblank all
            for c in comps_all:
                try: c.Unblank()
                except Exception: pass

# NEW: isolate and capture MULTIPLE targets together (+ optional reference)
def isolate_and_capture_multi(session, work_part, root, targets, out_png: Path, w, h,
                              ref_comp=None, ref_include_subtree=False):
    """
    Blanks everything, then unblanks all 'targets' (and optionally their subtrees),
    also unblanks the reference component if provided. Then captures one image.
    """
    comps_all = collect_all_components(root)
    snap = snapshot_blank_states(comps_all)
    try:
        # Blank all
        for c in comps_all:
            try: c.Blank()
            except Exception: pass
        # Unblank ALL requested targets and handle subtree per target (FIXED)
        for target in (targets or []):
            try: target.Unblank()
            except Exception: pass
            if not ISOLATE_ENTIRE_SUBTREE:
                for ch in target.GetChildren():
                    try: ch.Blank()
                    except Exception: pass
            else:
                stk = list(target.GetChildren())
                while stk:
                    ch = stk.pop()
                    try: ch.Unblank()
                    except Exception: pass
                    for g in ch.GetChildren():
                        stk.append(g)
        # Also unblank reference component
        if ref_comp is not None and all(ref_comp is not t for t in (targets or [])):
            unblank_component_and_optionally_subtree(ref_comp, ref_include_subtree)
        time.sleep(SLEEP_AFTER_VISIBILITY_SEC)
        ok, method = fit_and_capture(session, work_part, out_png, w, h)
        return ok, method, ""
    except Exception as e:
        return False, "Exception", str(e)
    finally:
        try:
            restore_blank_states(snap)
        except Exception:
            for c in comps_all:
                try: c.Unblank()
                except Exception: pass
# ------------------------ Main ------------------------
def main(profile_name: str = "component", overrides: Optional[dict] = None):
    _apply_profile(profile_name, overrides)
    session = NXOpen.Session.GetSession()
    log_open(session)
    summary_rows = []
    started = datetime.now()
    try:
        wp = session.Parts.Work
        if wp is None:
            log("ERROR: No Work Part open."); return
        # Optionally redirect output directories beside the Work Part
        global ACTIVE_OUTPUT_DIR
        global ACTIVE_STRUCTURED_OUTPUT_DIR
        global ACTIVE_SUMMARY_CSV
        if USE_WORK_PART_DIR:
            try:
                part_dir = Path(wp.FullPath).parent if getattr(wp, "FullPath", "") else Path.cwd()
            except Exception:
                part_dir = Path.cwd()
            if STRUCTURED_ONLY_EXPORT:
                ACTIVE_OUTPUT_DIR = part_dir / "NX screenshots structured"
                ACTIVE_STRUCTURED_OUTPUT_DIR = part_dir / "NX screenshots structured"
            else:
                ACTIVE_OUTPUT_DIR = part_dir / "NX screenshots"
                ACTIVE_STRUCTURED_OUTPUT_DIR = part_dir / "NX screenshots structured"
            ACTIVE_SUMMARY_CSV = part_dir / "nx_screenshot_summary.csv"
        if not STRUCTURED_ONLY_EXPORT:
            ok, err = ensure_dir(ACTIVE_OUTPUT_DIR)
            if not ok:
                log(f"ERROR: Cannot write to OUTPUT_DIR '{ACTIVE_OUTPUT_DIR}': {err}"); return
            log(f"Output directory: {ACTIVE_OUTPUT_DIR.resolve()}")
        if STRUCTURED_EXPORT_ENABLED:
            ok, err = ensure_dir(ACTIVE_STRUCTURED_OUTPUT_DIR)
            if not ok:
                log(f"ERROR: Cannot write to STRUCTURED_OUTPUT_DIR '{ACTIVE_STRUCTURED_OUTPUT_DIR}': {err}"); return
            log(f"Structured output directory: {ACTIVE_STRUCTURED_OUTPUT_DIR.resolve()}")

        # One-time UF env test (optional)
        if WRITE_ENV_TEST_ON_START:
            try:
                test_root = ACTIVE_STRUCTURED_OUTPUT_DIR if STRUCTURED_ONLY_EXPORT else ACTIVE_OUTPUT_DIR
                test_path = test_root / "~env_test.png"
                _capture_with_uf_disp(session, test_path)
                log(f"Wrote environment test (UF_DISP) to: {test_path} -> exists={test_path.is_file()}")
            except Exception as e:
                log(f"Env test failed: {e}")

        if not CSV_PATH.is_file():
            log(f"ERROR: CSV not found: {CSV_PATH}"); return

        # Read raw values BEFORE any expansion; combined capture uses original row name
        pns_raw = read_part_numbers(CSV_PATH, CSV_PN_COLUMN)
        log(f"Loaded {len(pns_raw)} rows from CSV column '{CSV_PN_COLUMN}'.")
        if VERBOSE_DEBUG and pns_raw[:5]:
            log("First few (raw): " + ", ".join(pns_raw[:5]))

        root = wp.ComponentAssembly.RootComponent
        if root is None:
            log("ERROR: No assembly root component found."); return
        comps = collect_all_components(root)
        log(f"Assembly components (incl. root): {len(comps)}")

        # Arrangement (optional)
        if ACTIVE_ARRANGEMENT_NAME:
            try:
                asm = wp.ComponentAssembly
                arrs = getattr(asm, "Arrangements", None)
                if arrs:
                    arr = arrs.FindObject(ACTIVE_ARRANGEMENT_NAME)
                    if arr:
                        asm.ActiveArrangement = arr
                        log(f"Activated arrangement: {ACTIVE_ARRANGEMENT_NAME}")
            except Exception as e:
                log(f"Could not activate arrangement '{ACTIVE_ARRANGEMENT_NAME}': {e}")

        # View/style
        if ORIENT_TO_ISO:
            try:
                if hasattr(wp.ModelingViews.WorkView, "SetIsometricView"):
                    wp.ModelingViews.WorkView.SetIsometricView()
                    log("Set view to Isometric (API).")
                else:
                    raise AttributeError
            except Exception:
                try:
                    iso = wp.ModelingViews.FindObject("Isometric")
                    wp.ModelingViews.WorkView.Orient(iso)
                    log("Set view to Isometric (named view).")
                except Exception:
                    log("Isometric not found; keeping current view.")
        if FORCE_SHADED_WITH_EDGES:
            try:
                dm = session.DisplayManager
                dm.RenderingStyle = NXOpen.DisplayManager.RenderingStyleType.ShadedWithEdges
                log("Forced display style: Shaded With Edges.")
            except Exception:
                log("Could not set Shaded With Edges; keeping style.")

        # Resolve always-show reference component once
        ref_comp = None
        ref_comp_name = ""
        if ALWAYS_SHOW_IDENTIFIER:
            want = norm(ALWAYS_SHOW_IDENTIFIER)
            for c in comps:
                if component_matches(c, want):
                    ref_comp = c
                    ref_comp_name = get_display_name(c) or "(unnamed)"
                    log(f"Always-show component resolved to: {ref_comp_name}")
                    break
        if ref_comp is None and ALWAYS_SHOW_IDENTIFIER:
            log(f"WARNING: ALWAYS_SHOW_IDENTIFIER '{ALWAYS_SHOW_IDENTIFIER}' not found. Continuing without reference component.")

        # Process per CSV row (to support combined capture when ref_comp is ON)
        total_rows = len(pns_raw)
        found_cnt, ok_cnt, fail_cnt = 0, 0, 0

        for i, row in enumerate(pns_raw, 1):
            log(f"[{i}/{total_rows}] Processing row '{row}'")
            expanded = expand_prefix_suffix_shorthand(row)
            if VERBOSE_DEBUG and len(expanded) > 1:
                log(f"Expanded shorthand '{row}' -> {', '.join(expanded)}")

            # If we have a reference component and exactly two expansions, do COMBINED capture
            if ref_comp is not None and len(expanded) == 2 and expanded[0] != expanded[1]:
                pn_a, pn_b = expanded[0], expanded[1]
                error_msg = ""
                capture_method = "None"
                status = "NOT_FOUND"
                matched_comp_name = ""
                out_file = ""
                try:
                    target_a = find_component_by_identifier(comps, pn_a)
                    target_b = find_component_by_identifier(comps, pn_b)
                    if target_a and target_b:
                        matched_comp_name = f"{get_display_name(target_a) or '(unnamed)'} + {get_display_name(target_b) or '(unnamed)'}"
                        found_cnt += 2
                        safe = safe_filename(row)  # name by ORIGINAL shorthand (unchanged rule)
                        # Combined image should always end with _ISO (per earlier requirement)
                        out_png = build_capture_path(row, "ISO", f"{safe}_ISO.png")
                        if not STRUCTURED_ONLY_EXPORT:
                            out_png = unique_path(out_png)
                        ok, capture_method, err = isolate_and_capture_multi(
                            session, wp, root, [target_a, target_b], out_png, IMG_WIDTH, IMG_HEIGHT,
                            ref_comp=ref_comp, ref_include_subtree=ALWAYS_SHOW_INCLUDE_SUBTREE
                        )
                        out_file = str(out_png)
                        if ok:
                            status = "OK"; ok_cnt += 1
                            mirror_structured_capture(
                                ACTIVE_STRUCTURED_OUTPUT_DIR, row, "ISO", out_png, capture_method, row,
                                capture_kind="combined_iso",
                            )
                        else:
                            status = "CAPTURE_FAIL"; error_msg = err or "capture failed"; fail_cnt += 1
                            log(f" !! Combined capture failed for '{row}': {error_msg}")
                    else:
                        # One/both not found -> fall back to individual captures
                        for idx, pn in enumerate(expanded):
                            pn_norm = norm(pn)
                            target = find_component_by_identifier(comps, pn)
                            mname = ""; ofile = ""; cmethod = "None"; st = "NOT_FOUND"; emsg = ""
                            if target is None:
                                log(f" !! NOT FOUND for '{pn}' using titles {ATTRIBUTE_NAMES} (fallbacks: {FALLBACK_NAME_CONTAINS})")
                                fail_cnt += 1
                            else:
                                mname = get_display_name(target) or "(unnamed)"
                                found_cnt += 1
                                safe = safe_filename_for_capture(pn)
                                suffix = "_ISO" if ALWAYS_SHOW_INCLUDE_SUBTREE else ""
                                slot_name = slot_name_for_expanded(expanded, idx, DEFAULT_SINGLE_TARGET)
                                out_png = build_capture_path(row, slot_name, f"{safe}{suffix}.png")
                                if not STRUCTURED_ONLY_EXPORT:
                                    out_png = unique_path(out_png)
                                ok, cmethod, err = isolate_and_capture(
                                    session, wp, root, target, out_png, IMG_WIDTH, IMG_HEIGHT,
                                    ref_comp=ref_comp, ref_include_subtree=ALWAYS_SHOW_INCLUDE_SUBTREE
                                )
                                ofile = str(out_png)
                                if ok:
                                    st = "OK"; ok_cnt += 1
                                    mirror_structured_capture(
                                        ACTIVE_STRUCTURED_OUTPUT_DIR,
                                        row,
                                        slot_name,
                                        out_png,
                                        cmethod,
                                        pn,
                                        capture_kind=capture_kind_for_expanded(expanded),
                                    )
                                else:
                                    st = "CAPTURE_FAIL"; emsg = err or "capture failed"; fail_cnt += 1
                                    log(f" !! Capture failed for '{pn}': {emsg}")
                            summary_rows.append({
                                "PartIdentifier": pn,
                                "MatchedComponent": mname,
                                "AlwaysShowComponent": ref_comp_name,
                                "OutputPNG": ofile,
                                "CaptureMethod": cmethod,
                                "Status": st,
                                "Error": emsg
                            })
                        # Continue to next CSV row
                        continue
                except Exception as e:
                    status = "EXCEPTION"; error_msg = f"{e}"; fail_cnt += 1
                    log(f" !! Exception while processing combined '{row}': {e}")
                    log(traceback.format_exc())
                # Summary for combined case (single row)
                summary_rows.append({
                    "PartIdentifier": row,
                    "MatchedComponent": matched_comp_name,
                    "AlwaysShowComponent": ref_comp_name,
                    "OutputPNG": out_file,
                    "CaptureMethod": capture_method,
                    "Status": status,
                    "Error": error_msg
                })
                log(f"Summary: requested_rows={total_rows}, matched={found_cnt}, ok={ok_cnt}, failed={fail_cnt}")
                continue

            # No reference OR not a two-part shorthand -> process individually (original behavior)
            for idx, pn in enumerate(expanded):
                pn_norm = norm(pn)
                target = None
                error_msg = ""
                capture_method = "None"
                status = "NOT_FOUND"
                matched_comp_name = ""
                out_file = ""
                try:
                    target = find_component_by_identifier(comps, pn)
                    if target is None:
                        log(f" !! NOT FOUND for '{pn}' using titles {ATTRIBUTE_NAMES} (fallbacks: {FALLBACK_NAME_CONTAINS})")
                        fail_cnt += 1
                    else:
                        matched_comp_name = get_display_name(target) or "(unnamed)"
                        found_cnt += 1
                        safe = safe_filename_for_capture(pn)
                        suffix = "_ISO" if ALWAYS_SHOW_INCLUDE_SUBTREE else ""
                        slot_name = slot_name_for_expanded(expanded, idx, DEFAULT_SINGLE_TARGET)
                        out_png = build_capture_path(row, slot_name, f"{safe}{suffix}.png")
                        if not STRUCTURED_ONLY_EXPORT:
                            out_png = unique_path(out_png)
                        ok, capture_method, err = isolate_and_capture(
                            session, wp, root, target, out_png, IMG_WIDTH, IMG_HEIGHT,
                            ref_comp=ref_comp, ref_include_subtree=ALWAYS_SHOW_INCLUDE_SUBTREE
                        )
                        out_file = str(out_png)
                        if ok:
                            status = "OK"; ok_cnt += 1
                            mirror_structured_capture(
                                ACTIVE_STRUCTURED_OUTPUT_DIR,
                                row,
                                slot_name,
                                out_png,
                                capture_method,
                                pn,
                                capture_kind=capture_kind_for_expanded(expanded),
                            )
                        else:
                            status = "CAPTURE_FAIL"; error_msg = err or "capture failed"; fail_cnt += 1
                            log(f" !! Capture failed for '{pn}': {error_msg}")
                except Exception as e:
                    status = "EXCEPTION"; error_msg = f"{e}"; fail_cnt += 1
                    log(f" !! Exception while processing '{pn}': {e}")
                    log(traceback.format_exc())
                summary_rows.append({
                    "PartIdentifier": pn,
                    "MatchedComponent": matched_comp_name,
                    "AlwaysShowComponent": ref_comp_name,
                    "OutputPNG": out_file,
                    "CaptureMethod": capture_method,
                    "Status": status,
                    "Error": error_msg
                })
            log(f"Summary: requested_rows={total_rows}, matched={found_cnt}, ok={ok_cnt}, failed={fail_cnt}")

    except Exception as e:
        log(f"FATAL: {e}")
        log(traceback.format_exc())
    finally:
        # Write summary CSV (includes AlwaysShowComponent column)
        try:
            with open(ACTIVE_SUMMARY_CSV, "w", newline="", encoding="utf-8") as f:
                w = csv.DictWriter(f, fieldnames=[
                    "PartIdentifier", "MatchedComponent", "AlwaysShowComponent",
                    "OutputPNG", "CaptureMethod", "Status", "Error"
                ])
                w.writeheader(); w.writerows(summary_rows)
            log(f"Wrote summary CSV: {ACTIVE_SUMMARY_CSV}")
        except Exception as e:
            log(f"Could not write summary CSV: {e}")
        log(f"Run time: {(datetime.now()-started).total_seconds():.1f}s")
        log_close()
