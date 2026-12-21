#!/usr/bin/env python3
"""从腾讯文档拉取备案表 → data/filing.xlsx + filing.json。

优先用环境变量 TENCENT_DOCS_TOKEN 走官方 sheet-mcp 接口（文档无需公开）；
未设置 token 时退回匿名导出（需「获得链接的人可查看」且允许匿名访问）。
"""
from __future__ import annotations

import csv
import io
import json
import os
import ssl
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
VENDOR = ROOT / "vendor" / "qq_sheet_export.py"
OUT_XLSX = DATA / "filing.xlsx"
OUT_META = DATA / "meta.json"
DOC_ID = "DS0ZwRnVRS1NURnF1"
DOC_URL = f"https://docs.qq.com/sheet/{DOC_ID}"
TABS = [("BB08J2", "成立备案2026年"), ("s0a1ij", "变更&终止&清算2026年")]
CHUNK_ROWS = 1000
CST = timezone(timedelta(hours=8))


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
                "ERROR: 文档未匿名开放（401）。请配置 TENCENT_DOCS_TOKEN，或在腾讯文档分享中改为「获得链接的人可查看」。",
                file=sys.stderr,
            )
            raise SystemExit(2)
        raise


def rows_via_token(token: str) -> dict[str, list[list[str]]]:
    from tdocs_mcp import SheetMCP

    m = SheetMCP(token)
    m.initialize()
    info = m.call("get_sheet_info", {"file_url": DOC_URL})
    sheets = {s["sheet_id"]: s for s in info.get("sheets", [])}
    out: dict[str, list[list[str]]] = {}
    for tab_id, title in TABS:
        sheet = sheets.get(tab_id)
        if sheet is None:
            prefix = title.strip()
            sheet = next((s for s in sheets.values() if s["sheet_name"].strip() == prefix), None)
        if sheet is None:
            raise SystemExit(f"文档里找不到子表：{title}")
        used = sheet.get("used_range") or {}
        n_rows = int(used.get("row_count") or sheet.get("row_count") or 0)
        n_cols = int(used.get("col_count") or sheet.get("col_count") or 0)
        rows: list[list[str]] = []
        for start in range(0, n_rows, CHUNK_ROWS):
            end = min(start + CHUNK_ROWS, n_rows) - 1
            res = m.call(
                "get_cell_data",
                {
                    "file_url": DOC_URL,
                    "sheet_id": sheet["sheet_id"],
                    "start_row": start,
                    "end_row": end,
                    "start_col": 0,
                    "end_col": max(n_cols - 1, 0),
                    "return_csv": True,
                },
            )
            rows.extend(csv.reader(io.StringIO(res.get("csv_data") or "")))
        while rows and not any(str(c).strip() for c in rows[-1]):
            rows.pop()
        print("read", title, "rows", len(rows), "cols", n_cols)
        if len(rows) < 2:
            raise SystemExit(f"{title} 读取为空，保留上一份快照")
        out[title] = rows
    return out


def rows_via_public() -> dict[str, list[list[str]]]:
    if not VENDOR.is_file():
        raise SystemExit(f"缺少 {VENDOR}")
    probe()
    out: dict[str, list[list[str]]] = {}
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
            with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
                out[title] = list(csv.reader(f))
    return out


def main():
    DATA.mkdir(parents=True, exist_ok=True)
    token = os.environ.get("TENCENT_DOCS_TOKEN", "").strip()
    if token:
        print("mode: token (sheet-mcp)")
        tables = rows_via_token(token)
    else:
        print("mode: public export")
        tables = rows_via_public()

    import openpyxl

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for _, title in TABS:
        ws = wb.create_sheet(title=title)
        for row in tables[title]:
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
        "synced_at": datetime.now(CST).strftime("%Y-%m-%d %H:%M:%S"),
        "sheets": [t for _, t in TABS],
    }
    OUT_META.write_text(json.dumps(meta, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("ok", OUT_XLSX, OUT_XLSX.stat().st_size)


if __name__ == "__main__":
    main()
