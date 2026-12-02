#!/usr/bin/env python3
"""
Build data.json for the Baharam Uncle Mess dashboard.

Downloads the live Excel workbook from OneDrive, reads member meal/bill
information and the summary totals, then writes a JSON file for index.html.
"""

import base64
import json
import os
import sys
import tempfile
import urllib.request
from datetime import datetime, timezone

import openpyxl
import requests


ONEDRIVE_SHARE_URL = os.environ["ONEDRIVE_SHARE_URL"]
SHEET_NAME = os.environ.get("SHEET_NAME")

DAY_COL_START = 2   # B
DAY_COL_END = 32     # AF (days 1-31)


def download_workbook(share_url: str) -> str:
    """Download the file from a public OneDrive share link."""
    session = requests.Session()
    session.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36"
        )
    })

    response = session.get(
        share_url, allow_redirects=False, timeout=30
    )

    if response.status_code in (301, 302, 303, 307, 308):
        real_url = response.headers.get("Location")
        if not real_url:
            raise RuntimeError("OneDrive redirect did not contain a Location URL")

        separator = "&" if "?" in real_url else "?"
        download_url = real_url + separator + "download=1"

        file_response = session.get(download_url, timeout=60)
        file_response.raise_for_status()

        tmp_path = os.path.join(
            tempfile.gettempdir(), "meal_chart_live.xlsx"
        )
        with open(tmp_path, "wb") as file:
            file.write(file_response.content)
        return tmp_path

    # Fallback for share links that do not redirect.
    encoded = base64.urlsafe_b64encode(
        share_url.encode("utf-8")
    ).decode("ascii").rstrip("=")

    api_url = (
        f"https://api.onedrive.com/v1.0/shares/u!{encoded}/root/content"
    )
    request = urllib.request.Request(
        api_url, headers={"User-Agent": "Mozilla/5.0"}
    )

    tmp_path = os.path.join(
        tempfile.gettempdir(), "meal_chart_live.xlsx"
    )
    with urllib.request.urlopen(request, timeout=60) as response:
        with open(tmp_path, "wb") as output:
            output.write(response.read())

    return tmp_path


def to_float(value, default=0.0):
    """Convert Excel numeric values safely to float."""
    try:
        if value is None or str(value).strip() in ("", "\u200b"):
            return default
        # Accommodate numbers stored with comma separators.
        if isinstance(value, str):
            value = value.replace(",", "").strip()
        return float(value)
    except (ValueError, TypeError):
        return default


def norm(value):
    return ()
