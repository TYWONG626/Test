# -*- coding: utf-8 -*-
"""Visible 03 Excel headers. Internal row keys stay unchanged."""

from __future__ import annotations

DISPLAY_HEADERS = {
    "dnac_ap_name": "catalog_ap_name",
    "dnac_port": "catalog_port",
    "visio_problem_types": "visio_text_differs",
    "visio_fix_ready": "step_04_may_write",
}

CANONICAL_HEADERS = {shown: key for key, shown in DISPLAY_HEADERS.items()}


def display_header(name: str) -> str:
    return DISPLAY_HEADERS.get(str(name or ""), str(name or ""))


def canonical_header(name: str) -> str:
    text = str(name or "").strip()
    return CANONICAL_HEADERS.get(text, text)


def canonicalize_headers(headers: list[str]) -> list[str]:
    return [canonical_header(name) for name in headers]


def header_has_catalog_name(headers) -> bool:
    names = {canonical_header(name) for name in headers if name}
    return "dnac_ap_name" in names
