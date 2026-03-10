
#!/usr/bin/env python3
"""
Insert boxplot/summary images into a PowerPoint by reading a table on each slide
and navigating a folder hierarchy derived from three columns:
 - Applied NES Grade
 - Part Thickness (mm)
 - Current

Folder layouts supported (relative to the PPTX folder by default):
A) <materials_root>/<Grade>_<Current>_<ThicknessRange>/
B) <materials_root>/<Grade>_root_folder/<Grade>/<Grade>_<Current>/<ThicknessRange>/
C) <materials_root>/<Grade>/<Grade>_<Current>/<ThicknessRange>/
D) <materials_root>/<Grade>/<ThicknessRange>/ (fallback)

In each thickness folder we expect image files named exactly:
 - boxplot_YP_(MPa).png  -> goes to placeholder named 'Yield'
 - boxplot_TS_(MPa).png  -> goes to placeholder named 'Tensile'
 - boxplot_El_%.png      -> goes to placeholder named 'Elongation'
 - summary_table.png     -> goes to placeholder named 'summary'

Behavior
--------
- Finds a table with headers: Applied NES Grade, Part Thickness (mm), Current.
- Uses the first complete data row.
- Chooses the thickness-range folder either by direct range or by locating the
  numeric value within available range folder names.
- Inserts images into placeholders (Yield, Tensile, Elongation, summary), preserves
  aspect ratio, centers, and removes the original placeholder when overlaying.

CLI:
Run: execute the script; it will prompt for the PPTX file name.
Output will be <name>_updated.pptx next to this script.
"""

from __future__ import annotations
from dataclasses import dataclass
from pathlib import Path
import re
import sys
import logging
import unicodedata
from typing import Dict, Optional, Tuple, List
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from PIL import Image

# --------------------------- Logging -----------------------------------------
logger = logging.getLogger("pptx_boxplots")

def setup_logging(level: str):
    lvl = getattr(logging, level.upper(), logging.INFO)
    logging.basicConfig(
        format="%(asctime)s %(levelname)-7s %(message)s",
        level=lvl,
        datefmt="%H:%M:%S",
    )
    logging.getLogger("pptx").setLevel(logging.WARNING)

# ---------------------- Header normalization helpers -------------------------
ZERO_WIDTHS = {"\u200b", "\u200c", "\ufeff"}

def normalize_header_text(s: str) -> str:
    if s is None:
        return ""
    s = unicodedata.normalize("NFC", s)
    for zw in ZERO_WIDTHS:
        s = s.replace(zw, "")
    s = s.lower().strip()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return s.strip()

# ----------------------------- PPT helpers -----------------------------------
def find_table_with_headers(slide, wanted_headers: List[str]):
    wanted_norm = [normalize_header_text(h) for h in wanted_headers]
    for shp in slide.shapes:
        if not getattr(shp, "has_table", False):
            continue
        tbl = shp.table
        if not (tbl.rows and tbl.columns):
            continue
        col_map: Dict[str, int] = {}
        for c in range(len(tbl.columns)):
            cell = tbl.cell(0, c)
            hdr = cell.text_frame.text if getattr(cell, "text_frame", None) else cell.text
            norm_hdr = normalize_header_text(hdr)
            col_map[norm_hdr] = c
        # Check if all required headers are present (with flexibility for "current")
        found = True
        for h in wanted_norm:
            if h not in col_map:
                if h == "current" and any("current" in k for k in col_map.keys()):
                    continue
                found = False
                break
        if found:
            # Map normalized header to column index; allow alternative "current process path"
            return shp, {h: col_map.get(h, col_map.get("current process path")) for h in wanted_norm}
    return None, {}

LABELS = ["Yield", "Tensile", "Elongation", "summary"]

def _shape_text(shape) -> str:
    try:
        if getattr(shape, "has_text_frame", False) and shape.text_frame:
            return (shape.text_frame.text or "").strip()
    except Exception:
        pass
    try:
        if getattr(shape, "has_table", False) and shape.table:
            return (shape.table.cell(0, 0).text or "").strip()
    except Exception:
        pass
    return ""

def _match_label(text: str, target: str) -> bool:
    t = (text or "").strip().lower()
    if target.lower() == "summary":
        return (t == "summary") or ("summary" in t)
    return t == target.lower()

def get_placeholder_by_name(slide, name: str):
    # First pass: exact shape.name
    for ph in slide.placeholders:
        try:
            _ = ph.placeholder_format.type
        except Exception:
            continue
        if getattr(ph, "name", None) == name:
            return ph
    # Second pass: by visible label text
    candidates = []
    for ph in slide.placeholders:
        try:
            _ = ph.placeholder_format.type
        except Exception:
            continue
        label = _shape_text(ph)
        if _match_label(label, name):
            candidates.append((getattr(ph, "left", 0), ph))
    if candidates:
        return sorted(candidates, key=lambda x: x[0])[0][1]
    return None

# ------------------------- Image placement helpers ---------------------------
def remove_shape(shape):
    try:
        sp = shape.element
        sp.getparent().remove(sp)
        return True
    except Exception:
        return False

def compute_fit_size(box_w, box_h, img_w_px, img_h_px):
    scale = min(box_w / img_w_px, box_h / img_h_px)
    return int(img_w_px * scale), int(img_h_px * scale)

def center_within_box(left, top, box_w, box_h, w_fit, h_fit):
    return left + (box_w - w_fit) // 2, top + (box_h - h_fit) // 2

def insert_image_into_placeholder(slide, ph, img_path: Path):
    box_left, box_top, box_w, box_h = ph.left, ph.top, ph.width, ph.height
    try:
        with Image.open(img_path) as im:
            img_w_px, img_h_px = im.size
    except Exception as e:
        logger.error("Unable to open image %s: %s", img_path, e)
        return None

    # Path A: use picture placeholder if available
    try:
        if getattr(ph, "placeholder_format", None) and ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE:
            pic = ph.insert_picture(str(img_path))
            w_fit, h_fit = compute_fit_size(box_w, box_h, img_w_px, img_h_px)
            new_left, new_top = center_within_box(box_left, box_top, box_w, box_h, w_fit, h_fit)
            pic.width = w_fit; pic.height = h_fit; pic.left = new_left; pic.top = new_top
            try:
                if hasattr(ph, "text_frame") and ph.text_frame:
                    ph.text_frame.text = ""
            except Exception:
                pass
            return pic
    except Exception:
        pass

    # Path B: overlay + remove original placeholder
    try:
        w_fit, h_fit = compute_fit_size(box_w, box_h, img_w_px, img_h_px)
        new_left, new_top = center_within_box(box_left, box_top, box_w, box_h, w_fit, h_fit)
        pic = slide.shapes.add_picture(str(img_path), new_left, new_top, width=w_fit, height=h_fit)
        try:
            if hasattr(ph, "text_frame") and ph.text_frame:
                ph.text_frame.text = ""
        except Exception:
            pass
        remove_shape(ph)
        return pic
    except Exception as e2:
        logger.error("Failed to insert image %s into placeholder '%s': %s", img_path, getattr(ph, "name", "?"), e2)
        return None

# ---------------------------- Thickness parsing ------------------------------
THICK_RANGE_RE = re.compile(r"^\s*([0-9]*\.?[0-9]+)\s*[\-\–—]\s*([0-9]*\.?[0-9]+)\s*$")

def normalize_dash(s: str) -> str:
    return s.replace("\u2013", "-").replace("\u2014", "-")

def parse_thickness_cell(raw: str):
    s = normalize_dash((raw or "").strip())
    if not s:
        return None, None, s
    m = THICK_RANGE_RE.match(s)
    if m:
        a = float(m.group(1)); b = float(m.group(2))
        if a > b: a, b = b, a
        return None, (a, b), f"{a:g}-{b:g}"
    try:
        return float(s), None, s
    except ValueError:
        try:
            import re as _re
            v = float(_re.findall(r"[0-9]*\.?[0-9]+", s)[0])
            return v, None, s
        except Exception:
            return None, None, s

# ------------------------------ Required headers -----------------------------
REQUIRED_HEADERS = ["Applied NES Grade", "Part Thickness (mm)", "Current"]

FILE_MAP = {
    "Yield": "boxplot_YP_(MPa).png",
    "Tensile": "boxplot_TS_(MPa).png",
    "Elongation": "boxplot_El_%.png",
    "summary": "summary_table.png",
}

@dataclass
class Combo:
    grade: str
    thickness_raw: str
    current: str

@dataclass
class FolderCandidate:
    path: Path
    grade: str
    current: str
    thickness: str

def resolve_current_column_index(col_map: Dict[str, int]) -> Optional[int]:
    exact_current = col_map.get(normalize_header_text("Current"))
    if exact_current is not None:
        return exact_current

    exact_current_path = col_map.get(normalize_header_text("Current Process Path"))
    if exact_current_path is not None:
        return exact_current_path

    for header, idx in col_map.items():
        if "current" in header:
            return idx
    return None

def select_first_complete_row(tbl, col_map: Dict[str, int]) -> Optional[Combo]:
    rows = len(tbl.rows)
    grade_idx = col_map.get(normalize_header_text("Applied NES Grade"))
    thickness_idx = col_map.get(normalize_header_text("Part Thickness (mm)"))
    current_idx = resolve_current_column_index(col_map)
    for r in range(1, rows):
        try:
            g = (tbl.cell(r, grade_idx).text or "").strip() if grade_idx is not None else ""
            t = (tbl.cell(r, thickness_idx).text or "").strip() if thickness_idx is not None else ""
            c = (tbl.cell(r, current_idx).text or "").strip() if current_idx is not None else ""
            if g and t:
                return Combo(g, t, c or "Current_process")
        except Exception:
            continue
    return None

def _thickness_variants(raw: str) -> List[str]:
    val, rng, norm = parse_thickness_cell(raw)
    variants = []
    if val is not None:
        variants.extend([f"{val:g}", f"{val:.1f}", f"{val:.2f}"])
    if rng is not None:
        variants.extend([norm, f"{rng[0]:.1f}-{rng[1]:.1f}", f"{rng[0]:.2f}-{rng[1]:.2f}"])
    ordered: List[str] = []
    seen = set()
    for item in variants:
        if item not in seen:
            ordered.append(item)
            seen.add(item)
    return ordered

def collect_flat_candidates(root: Path, grade: str, current: str) -> List[FolderCandidate]:
    candidates: List[FolderCandidate] = []
    prefix = f"{grade}_{current}_"
    if not root.exists():
        return candidates

    for child in root.rglob("*"):
        if not child.is_dir():
            continue
        name = child.name
        if not name.startswith(prefix):
            continue
        thickness = name[len(prefix):]
        if not thickness:
            continue
        candidates.append(FolderCandidate(path=child, grade=grade, current=current, thickness=thickness))
    return candidates

def find_flat_combo_dir(root: Path, grade: str, current: str, thickness_value: str) -> Optional[Path]:
    if not root.exists():
        return None

    flat_candidates = collect_flat_candidates(root, grade, current)

    thickness_variants = _thickness_variants(thickness_value)
    for thickness in thickness_variants:
        target_name = f"{grade}_{current}_{thickness}"
        for candidate in flat_candidates:
            if candidate.path.name == target_name:
                return candidate.path

    val, rng, _ = parse_thickness_cell(thickness_value)
    if rng is not None:
        return None
    if val is None:
        return None

    matches = []
    for candidate in flat_candidates:
        cand_val, cand_rng, _ = parse_thickness_cell(candidate.thickness)
        if cand_rng is None:
            continue
        lo, hi = cand_rng
        if (lo - 1e-6) <= val <= (hi + 1e-6):
            matches.append((hi - lo, lo, candidate.path))
    if not matches:
        return None
    matches.sort(key=lambda x: (x[0], x[1]))
    return matches[0][2]

def choose_nested_base_dir(root: Path, grade: str, current: str) -> Path:
    root_wrapper = root / f"{grade}_root_folder"
    wrapped_grade_dir = root_wrapper / grade
    direct_grade_dir = root / grade
    candidate_grade_dirs = [wrapped_grade_dir, direct_grade_dir]

    if root.name == f"{grade}_root_folder":
        candidate_grade_dirs.insert(0, root / grade)
    elif root.name == grade:
        candidate_grade_dirs.insert(0, root)

    deduped_grade_dirs: List[Path] = []
    seen = set()
    for grade_dir in candidate_grade_dirs:
        key = str(grade_dir)
        if key in seen:
            continue
        deduped_grade_dirs.append(grade_dir)
        seen.add(key)

    for grade_dir in deduped_grade_dirs:
        curr_dir_named = grade_dir / f"{grade}_{current}"
        if curr_dir_named.exists():
            return curr_dir_named

    for grade_dir in deduped_grade_dirs:
        if grade_dir.exists():
            logger.info(" Folder %s not found; falling back to %s", grade_dir / f"{grade}_{current}", grade_dir)
            return grade_dir

    logger.info(
        " Grade folder not found in either %s or %s; defaulting to wrapped path",
        wrapped_grade_dir,
        direct_grade_dir,
    )
    return wrapped_grade_dir

# ------------------------------ Updated Logic --------------------------------
def find_thickness_folder(thickness_value: str, base_dir: Path) -> Optional[Path]:
    if not base_dir.exists():
        logger.error("Thickness base directory does not exist: %s", base_dir)
        return None
    val, rng, norm = parse_thickness_cell(thickness_value)
    if val is None and rng is None:
        logger.error("Cannot parse thickness value: '%s'", thickness_value)
        return None
    # Step 1: Try exact match with multiple numeric formats
    if val is not None:
        for fmt in [f"{val:g}", f"{val:.1f}", f"{val:.2f}"]:
            candidate = base_dir / fmt
            if candidate.exists():
                return candidate
    # Step 2: If range provided in cell, check direct folder match
    if rng is not None:
        for candidate in [base_dir / norm,
                          base_dir / f"{rng[0]:.1f}-{rng[1]:.1f}",
                          base_dir / f"{rng[0]:.2f}-{rng[1]:.2f}"]:
            if candidate.exists():
                return candidate
    # Step 3: Fallback to searching ranges that contain the value
    eps = 1e-6
    matches = []
    for child in base_dir.iterdir():
        if not child.is_dir():
            continue
        m = re.match(r"^\s*([0-9]*\.?[0-9]+)\s*[\-\u2013\u2014]\s*([0-9]*\.?[0-9]+)\s*$", child.name)
        if not m:
            continue
        a = float(m.group(1)); b = float(m.group(2))
        lo, hi = (a, b) if a <= b else (b, a)
        if val is not None and (lo - eps) <= val <= (hi + eps):
            matches.append((hi - lo, lo, child))
    if not matches:
        logger.error("No thickness range folder in %s contains value %s", base_dir, val)
        return None
    matches.sort(key=lambda x: (x[0], x[1]))
    return matches[0][2]

def process_presentation(pptx_in: Path, pptx_out: Path, materials_root: Optional[Path] = None) -> int:
    if not pptx_in.exists():
        logger.error("Presentation not found: %s", pptx_in)
        return 1
    try:
        prs = Presentation(str(pptx_in))
    except Exception as e:
        logger.error("Failed to open presentation: %s", e)
        return 1

    root = materials_root or pptx_in.parent

    slides_modified = 0
    images_inserted = 0

    # NEW: collect detailed missing records for summary logging
    missing_records: List[Tuple[int, str, str, str, str, str]] = []  # (slide_idx, grade, current, thickness, label, expected_path)

    for si, slide in enumerate(prs.slides, start=1):
        logger.info("Slide %d/%d", si, len(prs.slides))
        tbl_shape, col_map = find_table_with_headers(slide, REQUIRED_HEADERS)
        if not tbl_shape:
            logger.info(" Skipping: no table with all required headers on this slide")
            continue

        tbl = tbl_shape.table
        combo = select_first_complete_row(tbl, col_map)
        if not combo:
            logger.warning(" No complete data row found; skipping this slide")
            continue

        grade = combo.grade.strip()
        current = combo.current.strip().replace(" ", "-")
        thickness = combo.thickness_raw.strip()

        thick_dir = find_flat_combo_dir(root, grade, current, thickness)
        if thick_dir is not None:
            logger.info(" Resolved flat combo folder: %s", thick_dir)
        else:
            base_dir = choose_nested_base_dir(root, grade, current)
            thick_dir = find_thickness_folder(thickness, base_dir)
            if not thick_dir:
                logger.error(" Could not resolve thickness directory for '%s' under %s", thickness, base_dir)
                # Record that all expected images are missing due to folder resolution failure
                for label, filename in FILE_MAP.items():
                    expected = str((base_dir / filename).resolve())
                    missing_records.append((si, grade, current, thickness, label, expected))
                continue

        ph_map = {label: get_placeholder_by_name(slide, label) for label in LABELS}
        used = 0

        for label, filename in FILE_MAP.items():
            ph = ph_map.get(label)
            if ph is None:
                # No placeholder—record as missing target
                missing_records.append((si, grade, current, thickness, f"{label} (no placeholder)", str((thick_dir / filename).resolve())))
                continue

            img_path = thick_dir / filename
            if not img_path.exists():
                logger.warning(" Missing image for %s: %s", label, img_path)
                # Record precise failure entry
                missing_records.append((si, grade, current, thickness, label, str(img_path.resolve())))
                continue

            inserted = insert_image_into_placeholder(slide, ph, img_path)
            if inserted is None:
                # Insertion failed—record
                missing_records.append((si, grade, current, thickness, f"{label} (insert failed)", str(img_path.resolve())))
                continue

            images_inserted += 1
            used += 1
            logger.info(" Inserted %s -> %s", filename, label)

        if used:
            slides_modified += 1
        else:
            logger.info(" No images inserted on this slide")

    # Save the presentation
    try:
        prs.save(str(pptx_out))
        logger.info("Saved updated presentation to: %s", pptx_out)
    except Exception as e:
        logger.error("Failed to save presentation to %s: %s", pptx_out, e)
        return 1

    # Summary
    logger.info("---- SUMMARY ----")
    logger.info("Slides modified: %d", slides_modified)
    logger.info("Images inserted: %d", images_inserted)

    # NEW: Detailed summary of missing entries
    if missing_records:
        logger.info("---- MISSING IMAGES SUMMARY ----")
        for si, g, c, t, lbl, path in missing_records:
            logger.info(
                " Slide %d | Grade=%s  Current=%s  Thickness=%s  Missing=%s  Expected=%s",
                si, g, c, t, lbl, path
            )

    return 0

# ----------------------- Prompt-based entry point ----------------------------
def prompt_main():
    setup_logging('INFO')
    try:
        script_dir = Path(__file__).resolve().parent
    except NameError:
        script_dir = Path.cwd()

    print(f"\nWorking directory: {script_dir}")
    pptx_in_name = input("Enter the PowerPoint filename to update (e.g., MyDeck.pptx): ").strip()
    while not pptx_in_name:
        pptx_in_name = input("Please enter a filename (e.g., MyDeck.pptx): ").strip()
    pptx_in = (script_dir / pptx_in_name).resolve()
    if not pptx_in.exists():
        print(f"\nERROR: File not found: {pptx_in}")
        return 1

    out_name = f"{pptx_in.stem}_updated.pptx"
    pptx_out = (script_dir / out_name).resolve()

    materials_root = pptx_in.parent
    print(f"\nInput : {pptx_in}\nOutput: {pptx_out}\nRoot  : {materials_root}")
    return process_presentation(pptx_in, pptx_out, materials_root)

if __name__ == "__main__":
    sys.exit(prompt_main())
