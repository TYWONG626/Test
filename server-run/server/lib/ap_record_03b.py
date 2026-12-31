# -*- coding: utf-8 -*-
"""Phase 1 AP lookup record, including split catalog rows."""

from __future__ import annotations

import re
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
    "record_status",
    "job",
    "related_ap_names",
    "DNAC_name",
    "NCE_name",
    "LLDP_name",
)


def _c(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _mac_key(value) -> str:
    return re.sub(r"[^0-9a-f]", "", _c(value).casefold())


def _record_status(row: dict) -> str:
    ident = _c(row.get("identity_class"))
    if ident and ident.casefold() != "ok":
        return ident
    need = _c(row.get("needs_person")).casefold()
    if need in {"yes", "y", "true", "1"}:
        return "needs_person"
    return "ok"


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


def _job(row: dict) -> str:
    return _c(row.get("story_bucket") or row.get("bucket") or row.get("work_group"))


def _row_macs(row: dict) -> list[str]:
    macs = []
    for key in ("mac", "DNAC_mac", "NCE_mac", "LLDP_mac"):
        mac = _mac_key(row.get(key))
        if mac and mac not in macs:
            macs.append(mac)
    return macs


def _index_compare_rows(pool: list[dict]) -> tuple[dict, dict, list[dict]]:
    by_name_mac: dict[tuple[str, str], dict] = {}
    by_name: dict[str, list[dict]] = {}
    visio_only = []
    for row in pool:
        cat_name = _c(row.get("dnac_ap_name"))
        vis_name = _c(row.get("visio_ap_name"))
        if cat_name:
            name_key = cat_name.casefold()
            by_name.setdefault(name_key, []).append(row)
            for mac in _row_macs(row):
                by_name_mac[(name_key, mac)] = row
        elif vis_name:
            visio_only.append(row)
    return by_name_mac, by_name, visio_only


def _compare_status(row: dict) -> str:
    return _c(row.get("reachability") or row.get("controller_status")).casefold()


def _compare_ip(row: dict) -> str:
    return _c(row.get("trusted_ip") or row.get("ip"))


def _take_compare_row(cat: dict, unused: list[dict]) -> dict:
    mac = _mac_key(cat.get("mac"))
    if mac:
        mac_hits = [row for row in unused if mac in _row_macs(row)]
        if len(mac_hits) == 1:
            unused.remove(mac_hits[0])
            return mac_hits[0]
    status = _c(cat.get("reachability")).casefold()
    ip = _c(cat.get("ip"))
    status_hits = [
        row
        for row in unused
        if _compare_status(row) == status and (not ip or _compare_ip(row) == ip)
    ]
    if len(status_hits) == 1:
        unused.remove(status_hits[0])
        return status_hits[0]
    if len(unused) == 1:
        row = unused[0]
        unused.clear()
        return row
    return {}


def build_03b_rows(result: dict, catalog_path: Path) -> list[dict]:
    catalog = _load_catalog(catalog_path)
    pool = list(result.get("all_results") or []) + list(result.get("visio_only_worklist") or [])
    _by_name_mac, by_name, visio_only = _index_compare_rows(pool)
    unused_by_name = {name: list(rows) for name, rows in by_name.items()}

    out = []
    seen_catalog = set()
    catalog_names = set()
    for cat in catalog:
        name = _c(cat.get("ap_name"))
        mac = _c(cat.get("mac"))
        key = (name.casefold(), _mac_key(mac))
        if key in seen_catalog:
            continue
        seen_catalog.add(key)
        catalog_names.add(name.casefold())
        paired = _take_compare_row(cat, unused_by_name.setdefault(name.casefold(), []))
        vis_name = _c(paired.get("visio_ap_name"))
        out.append(
            {
                "ap_name": name,
                "ip": _c(cat.get("ip")),
                "switch": _c(cat.get("trusted_switch")),
                "interface_port": _c(cat.get("trusted_port")),
                "mac": mac,
                "status": _c(cat.get("reachability")),
                "ap_vendor": _c(cat.get("ap_vendor")),
                "switch_vendor": _c(cat.get("switch_vendor")),
                "information_from": _info_from(cat),
                "on_visio": "yes" if vis_name else "no",
                "visio_ap_name": vis_name,
                "visio_file": _visio_file(paired) if vis_name else "",
                "visio_page": _visio_page(paired) if vis_name else "",
                "record_status": _record_status(cat),
                "job": _job(paired),
                "related_ap_names": _c(cat.get("related_ap_names") or paired.get("related_ap_names")),
                "DNAC_name": _c(cat.get("DNAC_name")),
                "NCE_name": _c(cat.get("NCE_name")),
                "LLDP_name": _c(cat.get("LLDP_name")),
            }
        )

    seen_visio = set()
    for row in visio_only:
        name = _c(row.get("visio_ap_name"))
        key = name.casefold()
        if not name or key in seen_visio or key in catalog_names:
            continue
        seen_visio.add(key)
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
                "record_status": "visio_only",
                "job": _job(row) or "Check this Visio AP on site",
                "related_ap_names": "",
                "DNAC_name": "",
                "NCE_name": "",
                "LLDP_name": "",
            }
        )
    out.sort(
        key=lambda row: (
            _c(row.get("ap_name")).casefold(),
            _mac_key(row.get("mac")),
            _c(row.get("visio_ap_name")).casefold(),
        )
    )
    return out


def _save_workbook(wb: Workbook, path: Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    candidates = [
        path,
        path.with_name(path.stem + "_new" + path.suffix),
    ]
    last_err: PermissionError | None = None
    for target in candidates:
        try:
            wb.save(target)
            if target != path:
                print(
                    "NOTE: Could not overwrite "
                    f"{path.name} (close it in Excel if open). Wrote: {target.name}",
                    flush=True,
                )
            return target
        except PermissionError as exc:
            last_err = exc
    raise PermissionError(
        f"Cannot save {path.name}. Close it in Excel, then re-run 03."
    ) from last_err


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
    wide = {
        "ap_name",
        "switch",
        "visio_ap_name",
        "visio_file",
        "visio_page",
        "information_from",
        "job",
        "related_ap_names",
        "DNAC_name",
        "NCE_name",
        "LLDP_name",
    }
    for i, col in enumerate(COLS, 1):
        width = 42 if col in wide else max(14, min(42, len(col) + 8))
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{len(rows) + 1}"
    note = wb.create_sheet("Read me", 0)
    note["A1"] = "03b AP record"
    note["A1"].font = Font(bold=True)
    note["A2"] = (
        "One row per catalog record, plus every Visio-only AP. "
        "Split catalog rows stay in this file. Use mac to tell two rows with the same AP name apart. "
        "record_status is ok, visio_only, or the 01 identity class. "
        "job is the 03 work for that row. "
        "switch and interface_port come from the catalog uplink. "
        "visio_file and visio_page are filled when the AP is on a drawing."
    )
    note["A3"] = f"Rows: {len(rows)}"
    note.column_dimensions["A"].width = 110
    return _save_workbook(wb, Path(path))
