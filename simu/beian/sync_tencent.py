#!/usr/bin/env python3
"""从腾讯文档拉取备案表 → data/filing.xlsx。需「获得链接的人可查看」。"""
from __future__ import annotations

import csv
import json
import ssl
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
VENDOR = ROOT / "vendor" / "qq_sheet_export.py"
OUT_XLSX = DATA / "filing.xlsx"
OUT_META = DATA / "meta.json"
DOC_ID = "DS0ZwRnVRS1NURnF1"
DOC_URL = f"https://docs.qq.com/sheet/{DOC_ID}"
TABS = [("BB08J2", "成立备案2026年"), ("s0a1ij", "变更&终止&清算2026年")]


def ssl_ctx():
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        return ssl._create_unverified_context()


def probe():
    url = f"https://docs.qq.com/dop-api/opendoc?id={DOC_ID}&normal=1&outformat=1&noEscape=1"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 BeianSync/1.0"})
    try:
        with urllib.request.urlopen(req, context=ssl_ctx(), timeout=40) as resp:
            if resp.status != 200 or not resp.read(50):
                raise SystemExit("opendoc 异常响应")
    except urllib.error.HTTPError as e:
        if e.code == 401:
            print(
                "ERROR: 文档未匿名开放（401）。请在腾讯文档分享中改为「获得链接的人可查看」。",
                file=sys.stderr,
            )
            raise SystemExit(2)
        raise


def main():
    if not VENDOR.is_file():
        raise SystemExit(f"缺少 {VENDOR}")
    DATA.mkdir(parents=True, exist_ok=True)
    probe()

    import openpyxl

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        for tab_id, title in TABS:
            csv_path = td / f"{tab_id}.csv"
            url = f"{DOC_URL}?tab={tab_id}"
            print("export", title, url)
            r = subprocess.run(
                [sys.executable, str(VENDOR), url, "-o", str(csv_path)],
                capture_output=True,
                text=True,
            )
            if r.returncode != 0:
                print(r.stdout)
                print(r.stderr, file=sys.stderr)
                raise SystemExit(r.returncode or 1)
            ws = wb.create_sheet(title=title)
            with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
                for row in csv.reader(f):
                    ws.append(row)
    wb.save(OUT_XLSX)
    # 生成浏览器快照，避免前端解析 xlsx
    snap = subprocess.run(
        [sys.executable, str(ROOT / "build_snapshot.py")],
        capture_output=True,
        text=True,
    )
    print(snap.stdout)
    if snap.returncode != 0:
        print(snap.stderr, file=sys.stderr)
        raise SystemExit(snap.returncode or 1)
    meta = {
        "docs_url": DOC_URL,
        "docs_id": DOC_ID,
        "source": "tencent-docs",
        "synced_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "sheets": [t for _, t in TABS],
    }
    OUT_META.write_text(json.dumps(meta, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("ok", OUT_XLSX, OUT_XLSX.stat().st_size)


if __name__ == "__main__":
    main()
