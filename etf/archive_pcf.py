#!/usr/bin/env python3
"""Archive the latest active-ETF PCF files and refresh the date list."""

import json
import os
import re
from datetime import datetime, timezone
from xml.etree import ElementTree as ET

import requests

ROOT = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(ROOT, "data")
SSE_CODES = ["581000", "581010", "581020", "581030", "581050", "581060", "581070", "581080", "581090"]
SZ_CODES = ["158900", "158901", "158902", "158903", "158905", "158906", "158907", "158908", "158909"]
SSE_HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Referer": "https://www.sse.com.cn/disclosure/fund/etflist/",
}
SZ_HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Referer": "https://www.szse.cn/",
}


def market_dates(market):
    folder = os.path.join(DATA, market)
    if not os.path.isdir(folder):
        return []
    dates = []
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        if re.fullmatch(r"\d{8}", name) and os.path.isdir(path) and any(os.scandir(path)):
            dates.append(name)
    return sorted(dates)


def price_dates():
    folder = os.path.join(DATA, "收盘价")
    if not os.path.isdir(folder):
        return []
    return sorted(name[:8] for name in os.listdir(folder) if name.endswith(".json") and name[:8].isdigit())


def write_manifest():
    os.makedirs(DATA, exist_ok=True)
    payload = {
        "sseDates": market_dates("沪市"),
        "szDates": market_dates("深市"),
        "priceDates": price_dates(),
        "updatedAt": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
    }
    with open(os.path.join(DATA, "manifest.json"), "w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    return payload


def archive_sse(session):
    day = ""
    for code in SSE_CODES:
        response = session.get(
            "https://query.sse.com.cn/etfDownload/downloadETF2Bulletin.do",
            params={"fundCode": code},
            headers=SSE_HEADERS,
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
        print(f"saved sse {code} {day}")
    return day


def archive_sz(session, day):
    saved = 0
    folder = os.path.join(DATA, "深市", day)
    for code in SZ_CODES:
        url = f"https://reportdocs.static.szse.cn/files/text/etf/ETF{code}{day}.txt"
        response = session.get(url, headers=SZ_HEADERS, timeout=20)
        if response.status_code != 200 or len(response.content) < 200:
            print(f"skip sz {code} {day} {response.status_code}")
            continue
        text = response.content.decode("gbk", errors="replace")
        if "申购赎回" not in text or "主动" not in text:
            print(f"skip sz {code} {day} not active")
            continue
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"ETF{code}{day}.txt")
        with open(path, "wb") as handle:
            handle.write(response.content)
        saved += 1
        print(f"saved sz {code} {day}")
    return saved


def archive_latest():
    session = requests.Session()
    day = archive_sse(session)
    archive_sz(session, day)
    manifest = write_manifest()
    print("dates", ",".join(manifest["sseDates"]))
    return day


if __name__ == "__main__":
    archive_latest()
