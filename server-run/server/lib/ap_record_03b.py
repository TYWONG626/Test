# -*- coding: utf-8 -*-
"""Phase 1 urgent AP record. Split-out catalog rows stay out of this file."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

COLS = (
    "ap_name",
    "ip",
    "switch",
    "interface_port",
    "mac",
    "status",
    "ap_vendor",
    "switch_vendor",
    "information_from",
    "on_visio",
    "visio_ap_name",
    "visio_file",
    "visio_page",
)


def _c(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _yes_identity(row: dict) -> bool:
    ident = _c(row.get("identity_class"))
    need = _c(row.get("needs_person")).casefold()
    if need in {"yes", "y", "true", "1"}:
        return False
    return ident in {"", "ok"}


def _load_catalog(path: Path) -> list[dict]:
    if not path.is_file():
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb["Catalog"] if "Catalog" in wb.sheetnames else wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return []
    header = [_c(c) for c in rows[0]]
    out = []
    for raw in rows[1:]:
        if not raw or all(c is None or _c(c) == "" for c in raw):
            continue
        item = {header[i]: raw[i] if i < len(raw) else "" for i in range(len(header)) if header[i]}
        if _c(item.get("ap_name")):
            out.append(item)
    return out


def _info_from(cat: dict) -> str:
    bits = []
    for label, key in (
        ("IP", "ip_source"),
        ("MAC", "mac_source"),
        ("status", "status_source"),
        ("switch", "uplink_source"),
        ("port", "uplink_source"),
        ("vendor", "vendor_source"),
    ):
        src = _c(cat.get(key))
        if src:
            bits.append(f"{label} from {src}")
    return "; ".join(bits)


def _visio_file(row: dict) -> str:
    raw = _c(row.get("visio_source_file") or row.get("source_file"))
    if not raw:
        return ""
    return Path(raw).name


def _visio_page(row: dict) -> str:
    return _c(row.get("visio_page") or row.get("page"))


def build_03b_rows(result: dict, catalog_path: Path) -> list[dict]:
    catalog = _load_catalog(catalog_path)
    pool = list(result.get("all_results") or []) + list(result.get("visio_only_worklist") or [])
    visio_by_catalog = {}
    visio_only = []
    for row in pool:
        cat_name = _c(row.get("dnac_ap_name"))
        vis_name = _c(row.get("visio_ap_name"))
        if cat_name and vis_name:
            visio_by_catalog[cat_name.casefold()] = row
        elif vis_name and not cat_name:
            visio_only.append(row)

    out = []
    seen = set()
    for cat in catalog:
        if not _yes_identity(cat):
            continue
        name = _c(cat.get("ap_name"))
        key = name.casefold()
        if key in seen:
            continue
        seen.add(key)
        paired = visio_by_catalog.get(key) or {}
        vis_name = _c(paired.get("visio_ap_name"))
        out.append(
            {
                "ap_name": name,
                "ip": _c(cat.get("ip")),
                "switch": _c(cat.get("trusted_switch")),
                "interface_port": _c(cat.get("trusted_port")),
                "mac": _c(cat.get("mac")),
                "status": _c(cat.get("reachability")),
                "ap_vendor": _c(cat.get("ap_vendor")),
                "switch_vendor": _c(cat.get("switch_vendor")),
                "information_from": _info_from(cat),
                "on_visio": "yes" if vis_name else "no",
                "visio_ap_name": vis_name,
                "visio_file": _visio_file(paired) if vis_name else "",
                "visio_page": _visio_page(paired) if vis_name else "",
            }
        )

    for row in visio_only:
        name = _c(row.get("visio_ap_name"))
        key = name.casefold()
        if not name or key in seen:
            continue
        seen.add(key)
        out.append(
            {
                "ap_name": name,
                "ip": _c(row.get("visio_ip")),
                "switch": _c(row.get("visio_switch") or row.get("switch_name")),
                "interface_port": _c(row.get("visio_port")),
                "mac": "",
                "status": "",
                "ap_vendor": _c(row.get("ap_vendor") or row.get("visio_vendor")),
                "switch_vendor": "",
                "information_from": "Visio drawing",
                "on_visio": "yes",
                "visio_ap_name": name,
                "visio_file": _visio_file(row),
                "visio_page": _visio_page(row),
            }
        )
    out.sort(key=lambda row: (_c(row.get("ap_name")).casefold(), _c(row.get("visio_ap_name")).casefold()))
    return out


def write_03b_ap_record(path: Path, result: dict, catalog_path: Path) -> Path:
    rows = build_03b_rows(result, catalog_path)
    wb = Workbook()
    ws = wb.active
    ws.title = "All APs"
    fill = PatternFill("solid", fgColor="1F4E79")
    font = Font(bold=True, color="FFFFFF")
    for i, col in enumerate(COLS, 1):
        cell = ws.cell(1, i, col)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for ri, row in enumerate(rows, 2):
        for ci, col in enumerate(COLS, 1):
            ws.cell(ri, ci, row.get(col, ""))
    for i, col in enumerate(COLS, 1):
        width = 42 if col in {"ap_name", "switch", "visio_ap_name", "visio_file", "visio_page", "information_from"} else max(14, min(42, len(col) + 8))
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{len(rows) + 1}"
    note = wb.create_sheet("Read me", 0)
    note["A1"] = "03b AP record"
    note["A1"].font = Font(bold=True)
    note["A2"] = (
        "One row per AP for an urgent lookup. Split-out catalog rows stay out of this file. "
        "Those rows remain on 01 and on 03 Source records not joined. "
        "switch and interface_port come from the catalog uplink. "
        "visio_file and visio_page are filled when the AP is on a drawing."
    )
    note["A3"] = f"Rows: {len(rows)}"
    note.column_dimensions["A"].width = 110
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path
