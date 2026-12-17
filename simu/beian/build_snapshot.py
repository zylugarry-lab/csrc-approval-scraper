#!/usr/bin/env python3
"""把 filing.xlsx 压成浏览器用的轻量 JSON（只保留汇总所需字段）。"""

from __future__ import annotations

import json
import re
from datetime import date, datetime
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
XLSX = DATA / "filing.xlsx"
OUT = DATA / "filing.json"
PTYPE_FILE = DATA / "ptype.json"
SCALE_FALLBACKS = [
    Path("/Users/luzhiyuan/Desktop/国泰海通/asset management/私募/产品备案/产品备案汇总.xlsx"),
]
HISTORY_FALLBACKS = [
    Path("/Users/luzhiyuan/Desktop/国泰海通/asset management/私募/产品备案/备案记录表20261204.xlsx"),
]

PRODUCT_TYPES = {"固定收益类", "权益类", "混合类", "期货和衍生品类"}
PTYPE_ALIAS = {
    "商品及金融衍生品类": "期货和衍生品类",
    "期货及商品衍生品类": "期货和衍生品类",
    "期货及衍生品类": "期货和衍生品类",
    "混合型": "混合类",
}


def norm_name(s) -> str:
    if s is None:
        return ""
    t = str(s).strip().replace(" ", "").replace("\u3000", "")
    t = re.sub(r"^(国泰海通|国泰君安|海通资管|海通)", "", t)
    t = re.sub(
        r"(单一资产管理计划|集合资产管理计划|定向资产管理合同|资产管理计划|资产管理合同)$",
        "",
        t,
    )
    return t


def as_iso(v):
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, (int, float)):
        # excel serial
        try:
            from openpyxl.utils.datetime import from_excel

            d = from_excel(v)
            if isinstance(d, datetime):
                return d.date().isoformat()
            if isinstance(d, date):
                return d.isoformat()
        except Exception:
            return None
    if isinstance(v, str):
        s = v.strip()
        m = re.match(r"^(\d{4})[./-](\d{1,2})[./-](\d{1,2})", s)
        if m:
            return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return None


def to_float(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").replace("，", "").strip())
    except ValueError:
        return None


def header_row(ws):
    return [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]


def col_index(headers, *names, default=None):
    cleaned = [str(h or "").replace("\n", "").strip() for h in headers]
    for n in names:
        if n in cleaned:
            return cleaned.index(n) + 1
    return default


def type_cols(headers):
    cleaned = [str(h or "").replace("\n", "").strip() for h in headers]
    return [i + 1 for i, h in enumerate(cleaned) if h == "类型"]


def load_ptype_file() -> dict[str, str]:
    if PTYPE_FILE.is_file():
        raw = json.loads(PTYPE_FILE.read_text(encoding="utf-8"))
        return {str(k): str(v) for k, v in raw.items() if v in PRODUCT_TYPES}
    return {}


def index_from_workbook(path: Path) -> dict[str, str]:
    index: dict[str, str] = {}
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    for name in wb.sheetnames:
        if not name.strip().startswith("成立备案"):
            continue
        ws = wb[name]
        rows = ws.iter_rows(values_only=True)
        try:
            headers = list(next(rows))
        except StopIteration:
            continue
        tcols = type_cols(headers)
        ptype_c = tcols[1] if len(tcols) >= 2 else (tcols[0] if tcols and tcols[0] > 5 else None)
        short_c = col_index(headers, "产品简称", "产品名称", default=3)
        full_c = col_index(headers, "产品全称", default=9)
        if not ptype_c:
            continue
        for row in rows:
            def cell(c, row=row):
                if c is None or c < 1 or c > len(row):
                    return None
                return row[c - 1]
            pt = str(cell(ptype_c) or "").strip()
            pt = PTYPE_ALIAS.get(pt, pt)
            if pt not in PRODUCT_TYPES:
                continue
            for c in (short_c, full_c):
                n = norm_name(cell(c))
                if n and n not in index:
                    index[n] = pt
    wb.close()
    return index


def scale_lookup() -> dict[str, float]:
    out: dict[str, float] = {}
    for path in SCALE_FALLBACKS:
        if not path.is_file():
            continue
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = ws.iter_rows(values_only=True)
        headers = [str(h or "").replace("\n", "").strip() for h in next(rows)]
        try:
            scale_i = headers.index("规模（万元）")
        except ValueError:
            wb.close()
            continue
        name_cols = []
        for key in ("产品全称", "产品简称", "产品名称"):
            if key in headers:
                name_cols.append(headers.index(key))
        for row in rows:
            if scale_i >= len(row):
                continue
            sc = to_float(row[scale_i])
            if sc is None:
                continue
            for i in name_cols:
                if i < len(row):
                    name = norm_name(row[i])
                    if name:
                        out[name] = sc
        wb.close()
        break
    return out


def build(path: Path = XLSX) -> dict:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    est_name = ch_name = None
    for n in wb.sheetnames:
        k = n.strip()
        if k.startswith("成立备案"):
            est_name = n
        if k.startswith("变更&终止&清算"):
            ch_name = n
    for n in wb.sheetnames:
        k = n.strip()
        if k.startswith("成立备案2026"):
            est_name = n
        if k.startswith("变更&终止&清算2026"):
            ch_name = n
    if not est_name or not ch_name:
        raise SystemExit(f"缺少工作表: est={est_name} ch={ch_name}")

    ptype_index: dict[str, str] = load_ptype_file()
    for hist in HISTORY_FALLBACKS:
        if hist.is_file():
            for k, v in index_from_workbook(hist).items():
                ptype_index.setdefault(k, v)
            break
    scales = scale_lookup()
    establish = []

    ws = wb[est_name]
    headers = None
    rows_iter = ws.iter_rows(values_only=True)
    headers = list(next(rows_iter))
    tcols = type_cols(headers)
    cat_c = tcols[0] if tcols else col_index(headers, "类型", default=2)
    ptype_c = tcols[1] if len(tcols) >= 2 else (tcols[0] if tcols else 13)
    date_c = col_index(headers, "成立时间", default=6)
    submit_c = col_index(headers, "提交日期")
    deadline_c = col_index(headers, "备案截至时间")
    scale_c = col_index(headers, "规模（万元）", default=11)
    scale_yi_c = col_index(headers, "规模（亿元）")
    short_c = col_index(headers, "产品简称", "产品名称", default=3)
    full_c = col_index(headers, "产品全称", default=9)
    seq_c = col_index(headers, "序号")

    for row in rows_iter:
        # row is 0-indexed tuple
        def cell(c):
            if c is None or c < 1 or c > len(row):
                return None
            return row[c - 1]

        cat = str(cell(cat_c) or "").strip()
        pt = str(cell(ptype_c) or "").strip()
        pt = PTYPE_ALIAS.get(pt, pt)
        short = cell(short_c)
        full = cell(full_c)
        if pt in PRODUCT_TYPES:
            for name in (short, full):
                n = norm_name(name)
                if n and n not in ptype_index:
                    ptype_index[n] = pt

        d = as_iso(cell(date_c))
        if not d:
            continue
        if seq_c and cell(seq_c) in (None, ""):
            continue
        if cat not in ("集合", "单一") or pt not in PRODUCT_TYPES:
            continue
        scale = to_float(cell(scale_c))
        if scale is None and scale_yi_c:
            yi = to_float(cell(scale_yi_c))
            if yi:
                scale = yi * 10000
        if scale is None:
            scale = scales.get(norm_name(short))
            if scale is None:
                scale = scales.get(norm_name(full))
        item = {
            "c": cat,
            "p": pt,
            "d": d,  # 成立时间
            "s": scale,
        }
        if submit_c:
            sd = as_iso(cell(submit_c))
            if sd:
                item["b"] = sd  # 提交
        if deadline_c:
            ud = as_iso(cell(deadline_c))
            if ud:
                item["u"] = ud  # 截止
        establish.append(item)

    change = []
    ws = wb[ch_name]
    rows_iter = ws.iter_rows(values_only=True)
    headers = list(next(rows_iter))
    cat_c = col_index(headers, "类型", default=1)
    name_c = col_index(headers, "产品名称", default=2)
    content_c = col_index(headers, "备案内容", default=3)
    eff_c = col_index(headers, "生效时间", default=4)
    sub_c = col_index(headers, "提交日期", default=5)
    dead_c = col_index(headers, "备案截至时间", default=6)

    for row in rows_iter:

        def cell(c):
            if c is None or c < 1 or c > len(row):
                return None
            return row[c - 1]

        content = str(cell(content_c) or "").strip()
        if not content:
            continue
        cat = str(cell(cat_c) or "").strip()
        name = cell(name_c)
        item = {
            "c": cat,
            "n": str(name).strip() if name is not None else "",
            "t": content,
        }
        for key, col in (("e", eff_c), ("b", sub_c), ("u", dead_c)):
            iso = as_iso(cell(col)) if col else None
            if iso:
                item[key] = iso
        # resolve ptype into snapshot for faster client
        pt = ptype_index.get(norm_name(name))
        if not pt:
            s = str(name or "")
            if any(k in s for k in ("债", "固收", "货币", "利率")):
                pt = "固定收益类"
        if pt:
            item["p"] = pt
            # 已匹配类型时不下发产品名，显著缩小 JSON
            item.pop("n", None)
        change.append(item)

    wb.close()
    return {
        "v": 1,
        "establish": establish,
        "change": change,
        # 产品类型已写入 change[].p，不再下发整表索引
        "counts": {"establish": len(establish), "change": len(change)},
    }


def main():
    DATA.mkdir(parents=True, exist_ok=True)
    # 若本地有历史成立表，刷新产品类型索引，供变更圈图使用
    for hist in HISTORY_FALLBACKS:
        if hist.is_file():
            idx = index_from_workbook(hist)
            PTYPE_FILE.write_text(json.dumps(idx, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
            print(f"wrote {PTYPE_FILE} keys={len(idx)}")
            break
    snap = build(XLSX)
    # compact separators
    text = json.dumps(snap, ensure_ascii=False, separators=(",", ":"))
    OUT.write_text(text, encoding="utf-8")
    print(
        f"wrote {OUT} bytes={OUT.stat().st_size} "
        f"est={snap['counts']['establish']} chg={snap['counts']['change']}"
    )


if __name__ == "__main__":
    main()
