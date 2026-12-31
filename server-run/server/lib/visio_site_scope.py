# -*- coding: utf-8 -*-
"""Limit step 04 Visio apply to one or more site folders (SSP, LGM, …)."""

from __future__ import annotations

import re
from datetime import date
from pathlib import Path
from typing import Iterable

_MONTHS = {
    "jan": 1,
    "january": 1,
    "feb": 2,
    "february": 2,
    "mar": 3,
    "march": 3,
    "apr": 4,
    "april": 4,
    "may": 5,
    "jun": 6,
    "june": 6,
    "jul": 7,
    "july": 7,
    "aug": 8,
    "august": 8,
    "sep": 9,
    "sept": 9,
    "september": 9,
    "oct": 10,
    "october": 10,
    "nov": 11,
    "november": 11,
    "dec": 12,
    "december": 12,
}
_ISO_DATE = re.compile(r"(20\d{2})-(\d{2})-(\d{2})")
_DMY_DATE = re.compile(
    r"\b(\d{1,2})[\s\-]+([A-Za-z]{3,9})[\s\-]+(20\d{2})\b"
)
_MDY_DATE = re.compile(
    r"\b([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(20\d{2})\b"
)
_COMPACT_DATE = re.compile(r"(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)")
_RETIRED = re.compile(
    r"(?i)(?:^|[\\/])(?:old|outdated|obsolete|obsolate|archive|backup|bak)(?:[\\/]|$)"
    r"|decom|discom|\(old\)"
)

# ALL_CAPS shorthand only, e.g. --SSP --ST1 (not --soft / --no-apply).
_SITE_SHORTHAND = re.compile(r"^--([A-Z][A-Z0-9_-]{1,14})$")
# ``--no-SSP`` skips that site. ``--NO-SSP`` stays an include named NO-SSP.
_EXCLUDE_SHORTHAND = re.compile(r"^--no-([A-Z][A-Z0-9_-]{1,14})$")


def peel_site_shorthand_flags(argv: list[str]) -> tuple[list[str], list[str], list[str]]:
    """Remove site tokens from *argv*.

    Returns ``(remaining, include codes, exclude codes)``.
    ``--SSP`` is an include. ``--no-SSP`` is an exclude.
    """
    sites: list[str] = []
    excluded: list[str] = []
    out: list[str] = []
    for arg in argv:
        skip = _EXCLUDE_SHORTHAND.match(arg)
        if skip:
            excluded.append(skip.group(1))
            continue
        m = _SITE_SHORTHAND.match(arg)
        if m:
            sites.append(m.group(1))
            continue
        out.append(arg)
    return out, sites, excluded


def normalize_site_list(values: Iterable[str] | None) -> frozenset[str]:
    if not values:
        return frozenset()
    return frozenset(_c(v) for v in values if _c(v))


def _c(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def drawing_path_segments(row: dict) -> list[str]:
    """Folder names in ``visio_source_file`` (excluding the .vsdx filename)."""
    src = _c(row.get("visio_source_file") or row.get("source_file")).replace("\\", "/")
    if not src:
        return []
    out: list[str] = []
    for part in Path(src).parts:
        if part.lower().endswith((".vsdx", ".vsd")):
            continue
        out.append(part)
    return out


def row_matches_sites(row: dict, sites: frozenset[str]) -> bool:
    """Match when a path segment equals the site code the user typed (case-insensitive).

    Examples: ``--GBG`` matches ``.../GBG/BPS/...`` and ``.../GBG/...``.
    ``--BPS`` matches only rows under a folder named exactly ``BPS``.
  ``--CSW`` does **not** match ``CSW (Cheung Sha Wan office)`` — use
    ``--site "CSW (Cheung Sha Wan office)"`` with the exact folder name.
    """
    if not sites:
        return True
    segments = drawing_path_segments(row)
    seg_fold = {s.casefold(): s for s in segments}
    for code in sites:
        if code.casefold() in seg_fold:
            return True
    return False


def resolve_site_scope(
    includes: Iterable[str] | None,
    excludes: Iterable[str] | None = None,
    *,
    all_sites: bool = False,
) -> tuple[frozenset[str], frozenset[str]]:
    """Return ``(include, exclude)`` folder names for step 04.

    Include empty and exclude empty means every site. Exclude alone means
    every site except those folders. The same folder on both lists is an error.
    ``--all-sites`` with an exclude is an error.
    """
    inc = normalize_site_list(includes)
    exc = normalize_site_list(excludes)
    if all_sites and (inc or exc):
        raise SystemExit(
            "--all-sites edits every site. Remove --site, --SSP, --no-SSP, and --exclude."
        )
    if all_sites:
        return frozenset(), frozenset()
    inc_fold = {code.casefold(): code for code in inc}
    exc_fold = {code.casefold(): code for code in exc}
    overlap = sorted(set(inc_fold) & set(exc_fold))
    if overlap:
        shown = ", ".join(inc_fold[key] for key in overlap)
        raise SystemExit(
            f"Site listed both to edit and to skip: {shown}. "
            "Remove it from --site/--SSP or from --no-SSP/--exclude."
        )
    return inc, exc


def filename_date(name: str) -> date | None:
    """Read a drawing date from the file name when one is written there."""
    text = Path(name).stem
    iso = _ISO_DATE.search(text)
    if iso:
        try:
            return date(int(iso.group(1)), int(iso.group(2)), int(iso.group(3)))
        except ValueError:
            return None
    dmy = _DMY_DATE.search(text)
    if dmy:
        month = _MONTHS.get(dmy.group(2).casefold())
        if month:
            try:
                return date(int(dmy.group(3)), month, int(dmy.group(1)))
            except ValueError:
                return None
    mdy = _MDY_DATE.search(text)
    if mdy:
        month = _MONTHS.get(mdy.group(1).casefold())
        if month:
            try:
                return date(int(mdy.group(3)), month, int(mdy.group(2)))
            except ValueError:
                return None
    compact = _COMPACT_DATE.search(text)
    if not compact:
        return None
    try:
        return date(int(compact.group(1)), int(compact.group(2)), int(compact.group(3)))
    except ValueError:
        return None


def drawing_family_key(path: Path) -> str:
    """Group drawings that compete as the current file for one site."""
    folder = path.parent.name.strip()
    file_match = re.match(r"^([A-Za-z0-9]+)", path.stem)
    file_code = file_match.group(1).upper() if file_match else ""
    paren = re.match(r"^([A-Za-z0-9]+(?:-[A-Za-z0-9]+)*)\s*[\(\[]", folder)
    if paren:
        folder_code = paren.group(1).upper()
    elif re.fullmatch(r"[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*", folder):
        folder_code = folder.upper()
    else:
        folder_code = folder.upper()
    if file_code and folder_code and file_code != folder_code and file_code in folder.upper():
        return file_code
    return folder_code or file_code


def _retired_drawing(path: Path) -> bool:
    return bool(_RETIRED.search(str(path)))


def _aps_count(value) -> int:
    try:
        return int(value or 0)
    except (TypeError, ValueError):
        return 0


def _read_02a_files(xlsx_path: Path) -> list[tuple[Path, int]]:
    if not xlsx_path.is_file():
        return []
    try:
        from openpyxl import load_workbook
    except Exception:
        return []
    try:
        wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    except Exception:
        return []
    rows_out: list[tuple[Path, int]] = []
    try:
        if "Files" not in wb.sheetnames:
            return []
        rows = wb["Files"].iter_rows(values_only=True)
        header = [str(cell or "").strip() for cell in next(rows, [])]
        if "source_file" not in header:
            return []
        src_i = header.index("source_file")
        aps_i = header.index("aps") if "aps" in header else None
        for row in rows:
            if not row or src_i >= len(row):
                continue
            src = Path(str(row[src_i] or "").strip())
            if src.suffix.casefold() != ".vsdx" or _retired_drawing(src):
                continue
            aps = _aps_count(row[aps_i] if aps_i is not None and aps_i < len(row) else 0)
            rows_out.append((src, aps))
        return rows_out
    finally:
        wb.close()


def drawing_write_plan_from_02a(xlsx_path: Path) -> dict:
    """Decide which multi-drawing folders and files step 04 may write.

    A `.vsd` copy is already skipped when the `.vsdx` is present.
    Several `.vsdx` files for different sites in one folder can be written.
    A no-AP companion file is left unchanged when one current AP drawing is clear.
    A folder stays held when two files both have APs, or a newer-looking file has 0 APs.
    """
    files = _read_02a_files(xlsx_path)
    if not files:
        return {
            "hold_folders": _hold_folders_from_02a_notes(xlsx_path),
            "skip_files": [],
            "notes": [],
        }
    by_folder: dict[Path, list[tuple[Path, int]]] = {}
    for path, aps in files:
        by_folder.setdefault(path.parent, []).append((path, aps))

    hold_folders: list[str] = []
    skip_files: list[str] = []
    notes: list[str] = []
    seen_hold: set[str] = set()

    for folder, items in sorted(by_folder.items(), key=lambda item: str(item[0]).lower()):
        if len(items) < 2:
            continue
        families: dict[str, list[tuple[Path, int]]] = {}
        for path, aps in items:
            families.setdefault(drawing_family_key(path), []).append((path, aps))
        folder_name = folder.name
        ambiguous = False
        writable: list[str] = []
        left: list[str] = []
        for family, group in sorted(families.items()):
            ap_files = [(path, aps) for path, aps in group if aps > 0]
            zero_files = [(path, aps) for path, aps in group if aps <= 0]
            if len(ap_files) >= 2:
                ambiguous = True
                break
            if len(ap_files) == 1:
                ap_path = ap_files[0][0]
                ap_day = filename_date(ap_path.name)
                newer_blank = False
                for zero_path, _aps in zero_files:
                    zero_day = filename_date(zero_path.name)
                    if zero_day and (ap_day is None or zero_day > ap_day):
                        newer_blank = True
                        break
                if newer_blank:
                    ambiguous = True
                    break
                writable.append(ap_path.name)
                left.extend(path.name for path, _aps in zero_files)
            else:
                left.extend(path.name for path, _aps in group)
        if ambiguous:
            key = folder_name.casefold()
            if key not in seen_hold:
                seen_hold.add(key)
                hold_folders.append(folder_name)
            notes.append(
                f"{folder_name}: more than one current AP drawing, or a newer-looking "
                "file has no APs. Step 04 does not write that site folder."
            )
            continue
        for path, aps in items:
            if aps <= 0:
                skip_files.append(str(path))
        if writable:
            shown_write = ", ".join(writable)
            shown_left = ", ".join(left) if left else "none"
            notes.append(
                f"{folder_name}: step 04 writes {shown_write}. "
                f"Left unchanged: {shown_left}."
            )
    return {
        "hold_folders": hold_folders,
        "skip_files": skip_files,
        "notes": notes,
    }


def _hold_folders_from_02a_notes(xlsx_path: Path) -> list[str]:
    """Older 02a workbooks named hold folders only in Read notes."""
    if not xlsx_path.is_file():
        return []
    try:
        from openpyxl import load_workbook
    except Exception:
        return []
    try:
        wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    except Exception:
        return []
    found: list[str] = []
    seen: set[str] = set()
    try:
        if "Read notes" not in wb.sheetnames:
            return []
        for row in wb["Read notes"].iter_rows(min_col=1, max_col=1, values_only=True):
            text = str(row[0] or "").strip()
            folded = text.casefold()
            if (
                "more than one unmarked drawing" not in folded
                and "step 04 does not write that site folder" not in folded
            ):
                continue
            left = text.split(":", 1)[0].strip()
            folder = left.replace("/", "\\").rstrip("\\").split("\\")[-1].strip()
            key = folder.casefold()
            if folder and key not in seen:
                seen.add(key)
                found.append(folder)
        return found
    finally:
        wb.close()


def hold_site_folders_from_02a(xlsx_path: Path) -> list[str]:
    """Site folders whose current AP drawing is still unclear."""
    return list(drawing_write_plan_from_02a(xlsx_path).get("hold_folders") or [])


def skip_write_files_from_02a(xlsx_path: Path) -> list[str]:
    """No-AP companion drawings that step 04 must leave unchanged."""
    return list(drawing_write_plan_from_02a(xlsx_path).get("skip_files") or [])


def hold_skip_reason(folder: str) -> str:
    return (
        f"site folder {folder} still has more than one current AP drawing, "
        "or a newer-looking file has no APs; step 04 left it unchanged"
    )


def row_on_hold_folder(row: dict, hold_folders: Iterable[str] | None) -> str:
    holds = normalize_site_list(hold_folders)
    if not holds:
        return ""
    for folder in holds:
        if row_matches_sites(row, frozenset({folder})):
            return folder
    src = _c(row.get("visio_source_file") or row.get("source_file") or row.get("_visio_source_file"))
    folded = src.replace("/", "\\").casefold()
    name = _c(row.get("dnac_ap_name") or row.get("catalog_ap_name")).replace("\\", "/").casefold()
    for folder in holds:
        token = folder.replace("/", "\\").casefold()
        if token and folded and token in folded:
            return folder
        if token and (name == token or name.startswith((token + "/", token + "_", token + "-"))):
            return folder
    return ""


def rewrite_02a_write_plan_notes(xlsx_path: Path) -> None:
    """Replace the inventory multi-drawing notes with the step 04 write plan."""
    if not xlsx_path.is_file():
        return
    plan = drawing_write_plan_from_02a(xlsx_path)
    notes = [str(item).strip() for item in (plan.get("notes") or []) if str(item).strip()]
    if not notes:
        return
    try:
        from openpyxl import load_workbook
    except Exception:
        return
    try:
        wb = load_workbook(xlsx_path)
    except Exception:
        return
    try:
        if "Read notes" not in wb.sheetnames:
            return
        sheet = wb["Read notes"]
        by_folder = {}
        for note in notes:
            folder = note.split(":", 1)[0].strip()
            if folder:
                by_folder[folder.casefold()] = note
        for row in sheet.iter_rows(min_col=1, max_col=1):
            cell = row[0]
            text = str(cell.value or "").strip()
            if "more than one unmarked drawing" not in text.casefold():
                continue
            left = text.split(":", 1)[0].strip()
            folder = left.replace("/", "\\").rstrip("\\").split("\\")[-1].strip()
            replacement = by_folder.get(folder.casefold())
            if replacement:
                cell.value = replacement
        wb.save(xlsx_path)
    finally:
        wb.close()


def row_on_skip_write_file(row: dict, skip_files: Iterable[str] | None) -> bool:
    src = _c(row.get("visio_source_file") or row.get("source_file")).replace("/", "\\")
    if not src:
        return False
    src_path = Path(src)
    src_name = src_path.name.casefold()
    src_folder = src_path.parent.name.casefold()
    for raw in skip_files or []:
        item = Path(_c(raw).replace("/", "\\"))
        if not item.name:
            continue
        if src.replace("\\", "/").casefold() == str(item).replace("\\", "/").casefold():
            return True
        if src_name == item.name.casefold() and src_folder == item.parent.name.casefold():
            return True
    return False


def apply_hold_site_scope(
    includes: frozenset[str],
    excludes: frozenset[str],
    hold_folders: Iterable[str] | None,
) -> frozenset[str]:
    """Skip hold folders on Apply. Refuse when the caller asked to edit one."""
    hold = normalize_site_list(hold_folders)
    if not hold:
        return excludes
    hold_fold = {name.casefold() for name in hold}
    blocked = sorted(code for code in includes if code.casefold() in hold_fold)
    if blocked:
        shown = ", ".join(blocked)
        raise SystemExit(
            f"Hold phase 2 for {shown}. "
            "That site folder still has more than one current AP drawing, "
            "or a newer-looking file has no APs. "
            "Mark or remove the older drawing and run phase 1 again."
        )
    merged = set(excludes)
    merged.update(hold)
    return frozenset(merged)


def filter_apply_by_sites(
    rows: list[dict],
    sites: frozenset[str],
    excludes: frozenset[str] | None = None,
) -> list[dict]:
    """Keep rows in *sites*, then drop rows under *excludes*.

    An empty include set means every site. ``--no-BPS`` drops only a folder
    named BPS, including ``GBG/BPS``. ``--no-GBG`` drops every drawing under GBG.
    """
    skipped = excludes or frozenset()
    kept = rows
    if sites:
        kept = [row for row in kept if row_matches_sites(row, sites)]
    if skipped:
        kept = [row for row in kept if not row_matches_sites(row, skipped)]
    return kept