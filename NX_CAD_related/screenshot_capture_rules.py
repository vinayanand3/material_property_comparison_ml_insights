import re
from typing import Sequence


def safe_filename(name: str) -> str:
    """Replace unsafe filename characters with underscores."""
    value = re.sub(r"[^A-Za-z0-9._\-]+", "_", name).strip("_")
    return value or "untitled"


def safe_filename_with_extra_underscore_if_no_slash(original: str) -> str:
    """
    Preserve the current vehicle-script naming rule for single-part rows:
    if the original identifier has no slash, double the first underscore.
    """
    value = safe_filename(original)
    if "/" not in original:
        value = value.replace("_", "__", 1)
    return value


def structured_slot_for_capture(
    expanded: Sequence[str],
    idx: int,
    *,
    default_single_target: str = "LH",
    single_capture_kind: str = "side",
) -> str:
    """
    Choose the structured export slot for a capture.

    `single_capture_kind="iso"` is used for single-part context/vehicle shots
    that should populate the ISO slot instead of overwriting LH.
    """
    if len(expanded) == 2 and expanded[0] != expanded[1]:
        return "RH" if idx == 0 else "LH"
    if single_capture_kind == "iso":
        return "ISO"
    return default_single_target
