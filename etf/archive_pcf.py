#!/usr/bin/env python3
"""Archive the latest SSE active-ETF PCF files and refresh the date list."""

import json
import os
import re
from datetime import datetime, timezone
from xml.etree import ElementTree as ET

import requests

ROOT = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(ROOT, "data")
SSE_CODES = ["581000", "581010", "581020", "581030", "581050", "581060", "581070", "581080", "581090"]
HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Referer": "https://www.sse.com.cn/disclosure/fund/etflist/",
}


def sse_dates():
    folder = os.path.join(DATA, "沪市")
    if not os.path.isdir(folder):
        return []
    dates = []
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        if re.fullmatch(r"\d{8}", name) and os.path.isdir(path) and any(os.scandir(path)):
            dates.append(name)
    return sorted(dates)


def write_manifest():
    os.makedirs(DATA, exist_ok=True)
    payload = {
        "sseDates": sse_dates(),
        "updatedAt": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
    }
    with open(os.path.join(DATA, "manifest.json"), "w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    return payload


def archive_latest():
    session = requests.Session()
    saved = []
    for code in SSE_CODES:
        response = session.get(
            "https://query.sse.com.cn/etfDownload/downloadETF2Bulletin.do",
            params={"fundCode": code},
            headers=HEADERS,
            timeout=30,
        )
        response.raise_for_status()
        if not response.content.startswith(b"<?xml"):
            raise RuntimeError(f"{code} 下载结果不是 XML")
        root = ET.fromstring(response.content)
        day = (root.findtext("TradingDay") or "").strip()
        if not re.fullmatch(r"\d{8}", day):
            raise RuntimeError(f"{code} 没有交易日")
        folder = os.path.join(DATA, "沪市", day)
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"ssepcf_{code}_{day}.xml")
        with open(path, "wb") as handle:
            handle.write(response.content)
        saved.append(path)
        print(f"saved {code} {day}")
    manifest = write_manifest()
    print("dates", ",".join(manifest["sseDates"]))
    return saved


if __name__ == "__main__":
    archive_latest()
