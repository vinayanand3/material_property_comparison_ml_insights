#!/usr/bin/env python3
"""
Insert NX screenshots into named placeholders by matching part numbers
from the target table column to image filenames.

Key behaviors:
- Works from current working directory (CWD) for files/folders.
- Prompts for missing CLI args (input/output PPTX, images folder).
- Default single (non slash-pair) parts go to LH (configurable via --single-target).
- Preserves aspect ratio and centers the image within placeholder bounds:
  * If target is a PICTURE placeholder -> insert_picture(), then resize+center (no cropping).
  * If target is a non-picture placeholder -> overlay a fitted picture and remove the placeholder.
- Clears placeholder text so “Click to add text” does not reappear.
- If a matched image filename contains "ISO" (case-insensitive), route to the ISO placeholder when available.
- Matches images that replace '/' with '_' in filenames, e.g. '745Z0_1_6RR0A_ISO'.

Enhancements for ISO logic:
- Placeholders 'ISO', 'LH', 'RH' are treated as eligible even if they contain label text (e.g., "ISO View").
- ISO override & detailed DEBUG logs when routing singles to ISO.
- Normalized index prefers ISO when ISO & non-ISO collide on same normalized key.
- ISO-first for singles/sides: if ISO placeholder exists and row resolves to LH/RH,
  try ISO filenames FIRST (e.g., 66326_6RR2A_ISO.png) before falling back.

UPDATED BEHAVIOR:
- Do NOT skip LH/RH planning after finding an ISO-first hit (removed `continue`).
- Do NOT "upgrade" LH/RH to ISO via ISO preference or override.
- If an LH/RH match ends up being an ISO file, attempt a non-ISO underscore variant; if absent, mark unmatched.
"""

from dataclasses import dataclass
from pathlib import Path
import json
import re
import sys
import logging
import argparse
import unicodedata
from typing import Dict, Optional
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from PIL import Image

# ------------------------------ Defaults ------------------------------------
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"}
TARGET_HEADER_DEFAULT = "Part Number​"
PREFERRED_PH_NAMES = ["ISO", "LH", "RH"]  # search order when present/empty
SINGLE_TARGET_DEFAULT = "LH"  # default for single parts (no slash-pair)

# ------------------------------ Logging -------------------------------------
logger = logging.getLogger("pptx_inserter")


def setup_logging(level: str):
    lvl = getattr(logging, level.upper(), logging.INFO)
    logging.basicConfig(
        format="%(asctime)s %(levelname)-7s %(message)s",
        level=lvl,
        datefmt="%H:%M:%S",
    )
    logging.getLogger("pptx").setLevel(logging.WARNING)


# ------------------------------ Helpers -------------------------------------
def normalize_header_text(s: str) -> str:
    if s is None:
        return ""
    s = unicodedata.normalize("NFC", s)
    # remove actual zero-width characters if present
    s = s.replace("\u200b", "").replace("\u200c", "").replace("\ufeff", "")
    s = s.lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return s.strip()


def headers_equivalent(a: str, b: str) -> bool:
    return normalize_header_text(a) == normalize_header_text(b)


def find_table_and_col_index(slide, header_text: str):
    wanted = header_text or ""
    for shp in slide.shapes:
        if not getattr(shp, "has_table", False):
            continue
        tbl = shp.table
        if tbl.rows and tbl.columns:
            for c in range(len(tbl.columns)):
                cell = tbl.cell(0, c)
                hdr = cell.text_frame.text if getattr(cell, "text_frame", None) else cell.text
                if headers_equivalent(hdr, wanted):
                    return shp, c
    return None, None


def normalize_key(s: str) -> str:
    s = (s or "").strip().lower()
    s = re.sub(r"[^a-z0-9]+", "", s)
    return s


def strip_trailing_iso_token(stem: str) -> str:
    """
    Remove a trailing 'ISO' token (case-insensitive) optionally preceded by
    a separator like '_', '-', or space.
    '745Z0_1_6RR0A_ISO' -> '745Z0_1_6RR0A'
    '745Z0_1_6RR0A-ISO' -> '745Z0_1_6RR0A'
    '745Z0_1_6RR0A ISO' -> '745Z0_1_6RR0A'
    """
    return re.sub(r"(?i)(?:[ _-]?iso)$", "", stem.strip())


def build_image_index(img_dir: Path):
    """
    Build two lookup dicts from *top level* of img_dir:
    - index: lowercased stem -> Path
    - norm_index: normalized stem (after removing a trailing ISO token) -> Path
    If both ISO and non-ISO map to the same normalized key, prefer ISO.
    """
    index = {}
    norm_index = {}
    if not img_dir.exists():
        logger.error("Image directory not found: %s", img_dir)
        return index, norm_index
    count = 0
    for p in img_dir.glob("*"):
        if p.is_file() and p.suffix.lower() in IMAGE_EXTS:
            stem_lc = p.stem.lower()
            stem_for_norm = strip_trailing_iso_token(p.stem)
            nkey = normalize_key(stem_for_norm)
            index.setdefault(stem_lc, p)
            # Prefer ISO if both ISO and non-ISO collide on same normalized key
            if nkey in norm_index:
                if ("iso" in p.stem.lower()) and ("iso" not in norm_index[nkey].stem.lower()):
                    norm_index[nkey] = p
            else:
                norm_index[nkey] = p
            count += 1
    logger.info("Indexed %d image(s) from: %s", count, img_dir)
    return index, norm_index


@dataclass
class StructuredRowRecord:
    row_key: str
    source_row: str
    folder: Path
    slots: Dict[str, Path]
    slot_meta: Dict[str, dict]


def safe_filename(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9._\-]+", "_", (name or "").strip()).strip("_") or "untitled"


def _structured_roots(img_dir: Path) -> list[Path]:
    roots = []
    seen = set()
    for candidate in [img_dir, img_dir / "NX screenshots structured", img_dir.parent / "NX screenshots structured"]:
        if candidate.exists() and candidate.is_dir():
            key = str(candidate.resolve())
            if key not in seen:
                roots.append(candidate)
                seen.add(key)
    return roots


def _load_manifest(manifest_path: Path) -> dict:
    try:
        with open(manifest_path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _slot_file_from_dir(row_dir: Path, slot: str) -> Optional[Path]:
    for ext in sorted(IMAGE_EXTS):
        candidate = row_dir / f"{slot}{ext}"
        if candidate.exists():
            return candidate
    return None


def _slot_looks_like_iso(slot: str, slot_meta: dict, slot_path: Path) -> bool:
    if slot == "ISO":
        return True
    capture_kind = str(slot_meta.get("capture_kind", "")).strip().lower()
    if capture_kind in {"iso_context", "combined_iso"}:
        return True
    source_file = str(slot_meta.get("source_file", "")).strip().lower()
    if "iso" in source_file:
        return True
    return "iso" in slot_path.stem.lower()


def build_structured_index(img_dir: Path):
    by_row_key: Dict[str, StructuredRowRecord] = {}
    by_source_row: Dict[str, StructuredRowRecord] = {}
    indexed_rows = 0

    for root in _structured_roots(img_dir):
        for row_dir in root.iterdir():
            if not row_dir.is_dir():
                continue

            manifest_path = row_dir / "manifest.json"
            manifest = _load_manifest(manifest_path) if manifest_path.exists() else {}
            source_row = " ".join(str(manifest.get("source_row", "")).split())
            slots: Dict[str, Path] = {}
            slot_meta: Dict[str, dict] = {}

            manifest_slots = manifest.get("slots", {}) if isinstance(manifest.get("slots"), dict) else {}
            for slot in ["ISO", "LH", "RH"]:
                entry = manifest_slots.get(slot)
                entry_file = entry.get("file") if isinstance(entry, dict) else None
                candidate = (row_dir / entry_file) if entry_file else None
                if candidate and candidate.exists():
                    slots[slot] = candidate
                    slot_meta[slot] = entry if isinstance(entry, dict) else {}
                    continue
                fallback = _slot_file_from_dir(row_dir, slot)
                if fallback:
                    slots[slot] = fallback
                    slot_meta[slot] = entry if isinstance(entry, dict) else {}

            if not slots and not manifest_path.exists():
                continue

            record = StructuredRowRecord(
                row_key=row_dir.name,
                source_row=source_row,
                folder=row_dir,
                slots=slots,
                slot_meta=slot_meta,
            )
            by_row_key.setdefault(record.row_key, record)
            if source_row:
                by_source_row.setdefault(normalize_key(source_row), record)
            indexed_rows += 1

    if indexed_rows:
        logger.info("Indexed %d structured CAD row folder(s)", indexed_rows)
    else:
        logger.info("No structured CAD row folders found near: %s", img_dir)

    return by_row_key, by_source_row


def resolve_structured_row(raw_text: str, by_row_key, by_source_row):
    normalized = " ".join((raw_text or "").split())
    if not normalized:
        return None, None

    row_key = safe_filename(normalized)
    if row_key in by_row_key:
        return by_row_key[row_key], f"row-key:{row_key}"

    source_key = normalize_key(normalized)
    if source_key in by_source_row:
        return by_source_row[source_key], f"source-row:{normalized}"

    return None, None


def placeholder_is_empty(ph):
    """
    Consider a placeholder 'eligible' if:
    - It's a picture placeholder, or
    - NAME is one of ISO/LH/RH (case-insensitive), or
    - VISIBLE TEXT indicates ISO/LH/RH (ISO can be contained; LH/RH must match), or
    - It's a text placeholder that is empty / 'click to add text'.
    """
    try:
        pf = getattr(ph, "placeholder_format", None)
        if pf and ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE:
            return True
        name = (getattr(ph, "name", "") or "").strip().lower()
        if name in {"iso", "lh", "rh"}:
            return True
        if getattr(ph, "has_text_frame", False) and ph.text_frame:
            txt = (ph.text_frame.text or "").strip()
            txt_lc = txt.lower()
            if txt == "" or "click to add text" in txt_lc:
                return True
            if "iso" in txt_lc:
                return True
            if txt_lc in {"lh", "rh"}:
                return True
        # fallback permissive
        return True
    except Exception:
        return True


def get_placeholder_by_name(slide, name: str):
    """
    Find a placeholder by:
    1) exact shape.name, then
    2) visible label text inside the placeholder (e.g., 'ISO' or 'ISO View')
    Returns left-most candidate if multiple are found.
    """
    candidates = []
    # Pass 1: exact name
    for ph in slide.placeholders:
        try:
            _ = ph.placeholder_format.type  # ensure it's a placeholder
        except Exception:
            continue
        if getattr(ph, "name", None) == name:
            candidates.append((ph.left, ph))
    if candidates:
        return sorted(candidates, key=lambda x: x[0])[0][1]
    # Pass 2: label text
    labeled = []
    for ph in slide.placeholders:
        try:
            _ = ph.placeholder_format.type
        except Exception:
            continue
        label = _shape_text(ph)
        if _match_label(label, name):
            labeled.append((ph.left, ph))
    if labeled:
        return sorted(labeled, key=lambda x: x[0])[0][1]
    return None


def remove_shape(shape):
    try:
        sp = shape.element
        sp.getparent().remove(sp)
        return True
    except Exception:
        return False


def compute_fit_size(box_w, box_h, img_w_px, img_h_px):
    scale = min(box_w / img_w_px, box_h / img_h_px)
    w_fit = int(img_w_px * scale)
    h_fit = int(img_h_px * scale)
    return w_fit, h_fit


def center_within_box(left, top, box_w, box_h, w_fit, h_fit):
    new_left = left + (box_w - w_fit) // 2
    new_top = top + (box_h - h_fit) // 2
    return new_left, new_top


def insert_image_into_placeholder(slide, ph, img_path: Path):
    box_left, box_top, box_w, box_h = ph.left, ph.top, ph.width, ph.height
    try:
        with Image.open(img_path) as im:
            img_w_px, img_h_px = im.size
    except Exception as e:
        logger.error("Unable to open image %s: %s", img_path, e)
        return None

    # Path A: picture placeholder
    try:
        if getattr(ph, "placeholder_format", None) and ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE:
            pic = ph.insert_picture(str(img_path))
            logger.info("Inserted (placeholder.insert_picture) %s -> '%s'", img_path.name, getattr(ph, "name", "?"))
            w_fit, h_fit = compute_fit_size(box_w, box_h, img_w_px, img_h_px)
            new_left, new_top = center_within_box(box_left, box_top, box_w, box_h, w_fit, h_fit)
            pic.width = w_fit
            pic.height = h_fit
            pic.left = new_left
            pic.top = new_top
            try:
                if hasattr(ph, "text_frame") and ph.text_frame:
                    ph.text_frame.text = ""
            except Exception:
                pass
            return pic
    except Exception as e:
        logger.debug("insert_picture failed for '%s': %s; using fallback overlay", getattr(ph, "name", "?"), e)

    # Path B: overlay + remove original placeholder
    try:
        w_fit, h_fit = compute_fit_size(box_w, box_h, img_w_px, img_h_px)
        new_left, new_top = center_within_box(box_left, box_top, box_w, box_h, w_fit, h_fit)
        pic = slide.shapes.add_picture(str(img_path), new_left, new_top, width=w_fit, height=h_fit)
        logger.info("Inserted (fallback overlay) %s over '%s' bounds", img_path.name, getattr(ph, "name", "?"))
        try:
            if hasattr(ph, "text_frame") and ph.text_frame:
                ph.text_frame.text = ""
        except Exception:
            pass
        if remove_shape(ph):
            logger.debug("Removed original placeholder '%s' after overlay", getattr(ph, "name", "?"))
        else:
            logger.debug("Could not remove original placeholder '%s' (non-fatal)", getattr(ph, "name", "?"))
        return pic
    except Exception as e2:
        logger.error("Failed to insert image %s into placeholder '%s': %s", img_path, getattr(ph, "name", "?"), e2)
        return None


def _underscore_variants_for_part(pn_clean: str):
    base = pn_clean.replace("/", "_").replace(" ", "_")
    variants = [
        base,           # e.g., '66326_6RR2A'
        f"{base}_ISO",  # e.g., '66326_6RR2A_ISO'
    ]
    if "/" not in pn_clean and "_" in base:
        variants.extend([
            base.replace("_", "__", 1),
            f"{base.replace('_', '__', 1)}_ISO",
        ])
    return variants


def _iso_specific_candidates(pn_clean: str, img_dir: Path):
    """
    Generate ISO-specific candidate filenames for a given part string.
    """
    candidates = []
    # explicit patterns next to filesystem (fast)
    for ext in IMAGE_EXTS:
        candidates.append(img_dir / f"{pn_clean} ISO{ext}")
        candidates.append(img_dir / f"{pn_clean}_ISO{ext}")
        candidates.append(img_dir / f"{pn_clean}-ISO{ext}")
    # underscore variants
    base = pn_clean.replace("/", "_").replace(" ", "_")
    iso_variant = f"{base}_ISO"
    for ext in IMAGE_EXTS:
        candidates.append(img_dir / f"{iso_variant}{ext}")
    return candidates


def match_iso_variant_for_part(
    pn: str,
    img_index_raw: dict,
    img_index_norm: dict,
    img_dir: Path
):
    """
    Try to find an ISO-specific image for the given part number.
    Checks both filesystem candidates and index lookups.
    Returns (Path, how) or (None, None).
    """
    pn_clean = (pn or "").strip()

    # A) explicit filesystem candidates
    for candidate in _iso_specific_candidates(pn_clean, img_dir):
        if candidate.exists():
            return candidate, "iso-candidate(fs)"

    # B) raw-index stems we expect to see for ISO
    raw_stems = set()
    base_underscore = pn_clean.replace("/", "_").replace(" ", "_")
    raw_stems.add(f"{base_underscore}_ISO")
    raw_stems.add(f"{pn_clean} ISO")
    raw_stems.add(f"{pn_clean}_ISO")
    raw_stems.add(f"{pn_clean}-ISO")

    for stem in raw_stems:
        stem_lc = stem.lower()
        if stem_lc in img_index_raw:
            p = img_index_raw[stem_lc]
            if "iso" in p.stem.lower():
                return p, "iso-candidate(raw-index)"

    # C) normalized index (trailing ISO removed)
    for stem in raw_stems:
        stem_no_iso = strip_trailing_iso_token(stem)
        nkey = normalize_key(stem_no_iso)
        if nkey in img_index_norm:
            p = img_index_norm[nkey]
            if "iso" in p.stem.lower():
                return p, "iso-candidate(norm-index)"

    return None, None


def match_image_for_part(pn: str, img_index_raw: dict, img_index_norm: dict, img_dir: Path):
    """
    General (ISO-agnostic) matcher.
    """
    pn_clean = (pn or "").strip()
    pn_lc = pn_clean.lower()
    norm = normalize_key(pn_clean)

    # 1) raw lowercased stem index
    if pn_lc in img_index_raw:
        return img_index_raw[pn_lc], "raw-stem"

    # 2) normalized stem index (image stems had trailing ISO removed)
    if norm in img_index_norm:
        return img_index_norm[norm], "normalized"

    # 3) explicit exact filenames
    for ext in IMAGE_EXTS:
        candidate = img_dir / f"{pn_clean}{ext}"
        if candidate.exists():
            return candidate, f"explicit({ext})"

    # 4) underscore variants (Windows-safe)
    for variant in _underscore_variants_for_part(pn_clean):
        for ext in IMAGE_EXTS:
            candidate = img_dir / f"{variant}{ext}"
            if candidate.exists():
                label = "underscore-variant" if not variant.endswith("_ISO") else "underscore-variant+ISO"
                return candidate, f"{label}({ext})"

    return None, None
def prefer_iso_variant_if_available(
    pn: str,
    current_img: Path,
    img_dir: Path,
    iso_slot_available: bool
):
    """
    If ISO placeholder exists but current_img is non-ISO, try to find an ISO file
    for the same part and prefer it.
    """
    if not iso_slot_available:
        return current_img, False, "no-iso-slot"
    try:
        if "iso" in current_img.stem.lower():
            return current_img, False, "already-iso"
    except Exception:
        pass
    pn_clean = (pn or "").strip()
    for candidate in _iso_specific_candidates(pn_clean, img_dir):
        if candidate.exists():
            return candidate, True, "iso-preferred"

    return current_img, False, "iso-not-found"


def parse_part_cell_text(raw: str, default_single_target: str = SINGLE_TARGET_DEFAULT):
    """
    Returns a list of tuples: (part_number_str, target_placeholder_name).
    - '74332/3 6RR0A' -> [('74332 6RR0A','RH'), ('74333 6RR0A','LH')]
    - '74366 6RR0A'   -> [('74366 6RR0A', default_single_target)]
    """
    if not raw:
        return []
    s = " ".join(raw.split()).strip()
    if not s:
        return []
    tokens = s.split()
    if len(tokens) == 1:
        return [(tokens[0], default_single_target)]
    left = tokens[0]
    suffix = " ".join(tokens[1:])
    suffix_clean = " ".join(suffix.split())

    if "/" in left:
        pre, post = left.split("/", 1)
        pre, post = pre.strip(), post.strip()
        if pre and post:
            if len(pre) >= len(post):
                first = f"{pre} {suffix_clean}"
                second = f"{pre[:-len(post)]}{post} {suffix_clean}"
            else:
                first = f"{pre} {suffix_clean}"
                second = f"{pre}{post} {suffix_clean}"
            return [(first, "RH"), (second, "LH")]

    single = f"{left} {suffix_clean}".strip()
    return [(single, default_single_target)]


def _shape_text(slide_shape) -> str:
    """Best-effort to extract visible text from a shape."""
    try:
        if getattr(slide_shape, "has_text_frame", False) and slide_shape.text_frame:
            return (slide_shape.text_frame.text or "").strip()
    except Exception:
        pass
    try:
        if getattr(slide_shape, "has_table", False) and slide_shape.table:
            return (slide_shape.table.cell(0, 0).text or "").strip()
    except Exception:
        pass
    return ""


def _match_label(text: str, target: str) -> bool:
    """
    True if visible text 'looks like' the target label.
    - ISO: accept exact 'ISO' or contains 'ISO' (e.g., 'ISO View')
    - LH/RH: require exact match (avoid false positives)
    """
    t = (text or "").strip().lower()
    if target == "ISO":
        return t == "iso" or "iso" in t
    return t == target.lower()


# ------------------------------ Main Work -----------------------------------
def process_presentation(
    pptx_in: Path,
    pptx_out: Path,
    img_dir: Path,
    target_header: str,
    default_single_target: str = SINGLE_TARGET_DEFAULT,
):
    if not pptx_in.exists():
        logger.error("Presentation not found: %s", pptx_in)
        return 1
    if not img_dir.exists():
        logger.error("Image folder not found: %s", img_dir)
        return 1

    img_index_raw, img_index_norm = build_image_index(img_dir)
    structured_by_row_key, structured_by_source_row = build_structured_index(img_dir)
    if not img_index_raw and not img_index_norm:
        logger.warning("No images indexed in: %s (extensions: %s)", img_dir, sorted(IMAGE_EXTS))

    prs = Presentation(str(pptx_in))
    logger.info("Opened presentation: %s (slides: %d)", pptx_in, len(prs.slides))

    total_slides_considered = 0
    slides_modified = 0
    images_inserted = 0
    unmatched_parts_global = []

    for si, slide in enumerate(prs.slides, start=1):
        logger.info("Slide %d/%d", si, len(prs.slides))
        total_slides_considered += 1

        tbl_shape, part_col = find_table_and_col_index(slide, target_header)
        if not tbl_shape:
            logger.info("  Skipping: no matching table/header '%s' on this slide", target_header)
            continue
        # Gather eligible named placeholders
        ph_by_name = {}
        for nm in PREFERRED_PH_NAMES:
            ph = get_placeholder_by_name(slide, nm)
            if ph is not None and placeholder_is_empty(ph):
                ph_by_name[nm] = ph

        if not ph_by_name:
            logger.info("  No eligible named placeholders (ISO/LH/RH) available; skipping")
            continue

        if logger.isEnabledFor(logging.DEBUG):
            dbg = {k: (getattr(v, "name", "?"), getattr(v, "left", "?"), getattr(v, "top", "?")) for k, v in ph_by_name.items()}
            logger.debug("  Discovered placeholders: %s", dbg)

        tbl = tbl_shape.table
        rows = len(tbl.rows)
        logger.debug("  Scanning %d table row(s) for part numbers in column %d", rows - 1, part_col)

        planned = []  # (target_name, img_path, part_number, how)
        unmatched_parts_local = []

        for r in range(1, rows):
            cell = tbl.cell(r, part_col)
            raw_text = cell.text_frame.text if getattr(cell, "text_frame", None) else cell.text
            raw_text = (raw_text or "").strip()
            s = " ".join(raw_text.split())
            if not s:
                continue

            structured_targets = set()
            structured_record, structured_how = resolve_structured_row(
                s,
                structured_by_row_key,
                structured_by_source_row,
            )
            if structured_record:
                logger.info(
                    "  Structured CAD row match via %s -> %s",
                    structured_how,
                    structured_record.folder,
                )
                for target, img_path in structured_record.slots.items():
                    if target not in ph_by_name:
                        continue
                    slot_meta = structured_record.slot_meta.get(target, {})
                    if target in {"LH", "RH"} and _slot_looks_like_iso(target, slot_meta, img_path):
                        logger.warning(
                            "  Ignoring structured %s slot for '%s' because it points to an ISO/context image: %s",
                            target,
                            s,
                            img_path.name,
                        )
                        continue
                    planned.append((target, img_path, s, f"structured:{structured_how}"))
                    structured_targets.add(target)

            # Composite ISO try for slash-pairs
            tokens = s.split()
            left = tokens[0]
            suffix_clean = " ".join(tokens[1:]).strip()
            if "/" in left and "ISO" in ph_by_name and "ISO" not in structured_targets:
                pre, post = left.split("/", 1)
                pre, post = pre.strip(), post.strip()
                if pre and post and suffix_clean:
                    composite_pn = f"{pre}/{post} {suffix_clean}"
                    img_iso, how_iso = match_image_for_part(composite_pn, img_index_raw, img_index_norm, img_dir)
                    if img_iso and "iso" in img_iso.stem.lower():
                        planned.append(("ISO", img_iso, composite_pn, f"{how_iso}+composite-iso"))
                    else:
                        logger.debug("  No composite ISO match for '%s'", composite_pn)

            # Standard expanded parsing for LH/RH/single
            parts_targets = parse_part_cell_text(s, default_single_target=default_single_target)

            for pn, target in parts_targets:
                if target in structured_targets:
                    logger.debug(
                        "  Structured slot already planned for target '%s'; part '%s' skipped",
                        target,
                        pn,
                    )
                    continue
                if target not in ph_by_name:
                    logger.debug("  Target '%s' unavailable or already filled; part '%s' skipped", target, pn)
                    continue

                iso_slot = "ISO" in ph_by_name

                # --- ISO-FIRST for singles/sides when ISO slot exists ---
                if iso_slot and target in {"LH", "RH"}:
                    img_iso, how_iso = match_iso_variant_for_part(pn, img_index_raw, img_index_norm, img_dir)
                    if img_iso:
                        logger.debug("  ISO-first hit for part '%s': %s (%s)", pn, img_iso.name, how_iso)
                        planned.append(("ISO", img_iso, pn, f"{how_iso}+iso-first"))
                    # NOTE: NO 'continue'—we still want to plan the LH/RH non-ISO insertion

                # Otherwise do the usual (but avoid ISO for LH/RH)
                img, how = match_image_for_part(pn, img_index_raw, img_index_norm, img_dir)
                if not img:
                    logger.warning("  No image match for part '%s'", pn)
                    unmatched_parts_local.append(pn)
                    continue

                # For LH/RH, do NOT up-convert to ISO. If the match is ISO, try a non-ISO fallback.
                if target in {"LH", "RH"}:
                    try:
                        if "iso" in img.stem.lower():
                            pn_clean = (pn or "").strip()
                            base = pn_clean.replace("/", "_").replace(" ", "_")
                            base_variants = [base]
                            if "/" not in pn_clean and "_" in base:
                                base_variants.append(base.replace("_", "__", 1))
                            found_non_iso = None
                            for variant in base_variants:
                                for ext in IMAGE_EXTS:
                                    cand = img_dir / f"{variant}{ext}"
                                    if cand.exists():
                                        found_non_iso = cand
                                        break
                                if found_non_iso is not None:
                                    break
                            if found_non_iso:
                                logger.debug("  Non-ISO override for %s target: %s -> %s", target, img.name, found_non_iso.name)
                                img = found_non_iso
                                how = f"{how}+force-noniso"
                            else:
                                logger.debug("  Non-ISO variant not found for '%s'; %s requires non-ISO. Marking unmatched.", pn, target)
                                unmatched_parts_local.append(pn)
                                continue
                    except Exception:
                        pass
                    enforced_target = target  # never override LH/RH to ISO
                else:
                    # Only for non-LH/RH (i.e., ISO target) do we try to prefer ISO versions
                    img2, swapped, why = prefer_iso_variant_if_available(pn, img, img_dir, iso_slot)
                    if swapped:
                        logger.debug("  ISO preference: switched %s -> %s for part '%s' (%s)", getattr(img, "name", "?"), getattr(img2, "name", "?"), pn, why)
                        img = img2
                        how = f"{how}+iso-preferred"

                    # ISO override only for non-LH/RH
                    enforced_target = target
                    try:
                        if "iso" in img.stem.lower():
                            if iso_slot:
                                logger.debug("  ISO override: %s -> ISO for image %s (part '%s')", target, img.name, pn)
                                enforced_target = "ISO"
                                how = f"{how}+iso-override"
                            else:
                                logger.debug("  ISO hinted by image %s but ISO placeholder not available; using '%s'", img.name, target)
                    except Exception:
                        pass

                planned.append((enforced_target, img, pn, how))

        if not planned:
            logger.info("  No image insertions planned on this slide")
            unmatched_parts_global.extend(unmatched_parts_local)
            continue

        used_targets = set()
        used_this_slide = 0

        for target, img, pn, how in planned:
            if target in used_targets:
                continue
            ph = ph_by_name.get(target)
            if not ph:
                continue
            logger.info("  Matched part '%s' via %s -> %s placeholder -> %s", pn, how, target, img.name)
            if insert_image_into_placeholder(slide, ph, img):
                used_targets.add(target)
                used_this_slide += 1
                images_inserted += 1

        if used_this_slide > 0:
            slides_modified += 1
        else:
            logger.info("  No images inserted on this slide")

        unmatched_parts_global.extend(unmatched_parts_local)

    # Save (always)
    try:
        prs.save(str(pptx_out))
        logger.info("Saved updated presentation to: %s", pptx_out)
    except Exception as e:
        logger.error("Failed to save presentation to %s: %s", pptx_out, e)
        return 1

    # Summary
    logger.info("------ SUMMARY ------")
    logger.info("Slides inspected: %d", total_slides_considered)
    logger.info("Slides modified : %d", slides_modified)
    logger.info("Images inserted : %d", images_inserted)
    if unmatched_parts_global:
        uniq = sorted(set(unmatched_parts_global))
        logger.info("Unmatched parts (%d unique): %s", len(uniq), uniq)

    return 0


# ------------------------------ CLI & Prompts --------------------------------
def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Insert NX screenshots into PPTX placeholders by part number.")
    p.add_argument("--in", dest="pptx_in", help="Input .pptx filename (in current directory)")
    p.add_argument("--out", dest="pptx_out", help="Output .pptx filename (in current directory)")
    p.add_argument("--imgdir", dest="img_dir", help="Images folder name (directory under current directory)")
    p.add_argument(
        "--header",
        dest="header",
        default=TARGET_HEADER_DEFAULT,
        help=f"Header text for part column (default: '{TARGET_HEADER_DEFAULT}')",
    )
    p.add_argument(
        "--log-level",
        dest="log_level",
        default="INFO",
        choices=["DEBUG", "INFO", "WARNING", "ERROR"],
        help="Logging verbosity (default: INFO)",
    )
    p.add_argument(
        "--single-target",
        dest="single_target",
        default=SINGLE_TARGET_DEFAULT,
        choices=["ISO", "LH", "RH"],
        help=f"Placeholder to use for single parts (default: {SINGLE_TARGET_DEFAULT})",
    )
    return p.parse_args(argv)


def prompt_if_missing(args):
    cwd = Path.cwd()
    if not args.pptx_in:
        print(f"\nCurrent directory: {cwd}")
        args.pptx_in = input("Enter the PPTX filename to update (e.g., P33A.pptx): ").strip()
    if not args.pptx_out:
        base = Path(args.pptx_in).stem if args.pptx_in else "presentation"
        args.pptx_out = input(f"Enter output PPTX filename [{base}-updated.pptx]: ").strip() or f"{base}-updated.pptx"
    if not args.img_dir:
        args.img_dir = input("Enter the images folder name (relative to current directory): ").strip()
    return args


def main(argv=None):
    args = parse_args(argv)
    args = prompt_if_missing(args)
    setup_logging(args.log_level)

    cwd = Path.cwd()
    pptx_in = cwd / args.pptx_in
    pptx_out = cwd / args.pptx_out
    img_dir = cwd / args.img_dir

    logger.info("CWD   : %s", cwd)
    logger.info("Input : %s", pptx_in)
    logger.info("Output: %s", pptx_out)
    logger.info("Images: %s", img_dir)
    logger.info("Header: %s", args.header)
    logger.info("Singles-> %s", args.single_target)
    logger.info("NOTE: For singles like '74366 6RR0A' that should go to RH, run with '--single-target RH'.")

    rc = process_presentation(
        pptx_in=pptx_in,
        pptx_out=pptx_out,
        img_dir=img_dir,
        target_header=args.header,
        default_single_target=args.single_target,
    )
    sys.exit(rc)


if __name__ == "__main__":
    main()
