#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把每月的午餐 Excel 變成網頁資料與菜單圖片。

用法： python3 tools/excel_to_menu.py 菜單.xlsx            先檢查，不寫入
       python3 tools/excel_to_menu.py 菜單.xlsx --write    寫入 data/menus.json 並產生 images/
只取「月菜單」那張表，其他工作表（食材、採購量、廠商）都不會進到網頁。
"""
import argparse
import datetime as dt
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from menu_core import DISH, NUT, check, fmt, load, save  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
norm = lambda s: re.sub(r"\s+", "", str(s or "")).replace("（", "(").replace("）", ")")
KEYS = [("全穀", 0), ("豆魚", 1), ("蔬菜類", 2), ("油脂", 3), ("水果類", 4), ("乳品", 5),
        ("熱量", 6), ("醣", 7), ("蛋白", 8), ("脂肪", 9)]
DISHKEY = {"主食": "staple", "主菜": "main", "副菜": "side", "青菜": "veg", "湯": "soup",
           "湯品": "soup", "水果": "extra", "附餐": "extra"}


def from_text(path):
    """上傳後變成 .txt 的 Excel：每張表以「## Sheet: 名稱」開頭、欄位用 Tab 分開。"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = None
    for line in Path(path).read_text("utf-8-sig").splitlines():
        if line.startswith("## Sheet:"):
            ws = wb.create_sheet(line[9:].strip()[:31])
            r = 0
            continue
        if ws is None or (r == 0 and not line.strip()):
            continue
        r += 1
        for c, v in enumerate(line.split("\t"), 1):
            v = v.strip()
            if re.fullmatch(r"\d{4}-\d\d-\d\d", v):
                ws.cell(r, c, dt.datetime.fromisoformat(v))
            elif re.fullmatch(r"-?\d+(\.\d+)?(E-?\d+)?", v):
                ws.cell(r, c, float(v))
            elif v:
                ws.cell(r, c, v).data_type = "s"
    return wb


def convert(path, ext):
    out = tempfile.mkdtemp()
    subprocess.run(["soffice", "--headless", "--convert-to", ext, "--outdir", out, str(path)],
                   check=True, capture_output=True, timeout=120)
    return next(Path(out).iterdir())


def coloured(cell):
    f = cell.fill
    if f is None or f.fill_type != "solid":
        return False
    c = f.fgColor
    if c.type == "theme":
        return c.theme not in (0,)
    return c.type == "rgb" and str(c.rgb)[-6:].upper() not in ("FFFFFF",)


def header(ws):
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 15)):
        names = {norm(c.value): c.column for c in row if c.value is not None}
        if "星期" in names and "主食" in names and "主菜" in names:
            return row[0].row, names
    return None


def read_sheet(ws, notes):
    hrow, names = header(ws)
    dish, nut = {}, {}
    for name, col in names.items():
        k = next((i for key, i in KEYS if key in name), None)
        if name in DISHKEY:
            dish[DISHKEY[name]] = col
        elif k is not None:
            nut[k] = col
        elif name not in ("星期", "日期", ""):
            notes.append(f"多了一欄「{name}」，網頁目前沒有放這一欄")
    miss = [d for d in DISH if d not in dish] + [NUT[i] for i in range(10) if i not in nut]
    if miss:
        notes.append(f"找不到欄位：{'、'.join(miss)}")
    top = [c for r in ws.iter_rows(min_row=1, max_row=hrow-1) for c in r if c.value is not None]
    texts = [str(c.value).strip() for c in top]
    # 標題可能是「115年12月」，也可能兩個月合一張：「116年01.02月」
    mt = next((x for x in (re.search(r"(\d+)\s*年\s*(\d+(?:\s*[.、,，\-~至到]\s*\d+)*)\s*月", t) for t in texts) if x), None)
    tmon = [int(x) for x in re.findall(r"\d+", mt[2])] if mt else []
    people = ""
    for c in top:
        if norm(c.value).startswith("人數"):
            nxt = [x for x in top if x.row == c.row and x.column > c.column]
            people = nxt[0].value if nxt else ""
            people = int(people) if isinstance(people, float) else people
    wcol = names["星期"]
    days, foot, wrong = [], "", []
    for r in range(hrow+1, ws.max_row+1):
        raw = ws.cell(r, wcol-1).value
        wd = re.sub(r"[週周]|星期", "", norm(ws.cell(r, wcol).value)).replace("ㄧ", "一")
        if isinstance(raw, dt.datetime):
            d = raw.date()
            if mt:                                   # 畫面只看得到月/日，年份以標題為準
                ty = int(mt[1]) + (1911 if int(mt[1]) < 1911 else 0)
                if d.year != ty:
                    wrong.append(f"{d.month}/{d.day}")
                    d = d.replace(year=ty)
        else:
            mm = re.fullmatch(r"(\d{1,2})[/月](\d{1,2})日?", norm(raw))
            if not mm or not mt:
                if raw and "國產" in str(raw):
                    foot = str(raw).strip()
                continue
            yy = int(mt[1])
            d = dt.date(yy+1911 if yy < 1911 else yy, int(mm[1]), int(mm[2]))
        if not wd and not ws.cell(r, dish["main"]).value:
            continue
        row = {"d": d.isoformat(), "wd": wd}
        for k in DISH:
            v = ws.cell(r, dish[k]).value if k in dish else None
            row[k] = re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""
        row["n"] = [fmt(ws.cell(r, nut[i]).value, i) if i in nut else "" for i in range(10)]
        if "soup" in dish and row["soup"] and coloured(ws.cell(r, dish["soup"])):
            row["sweet"] = True
        others = [row[k] for k in ("side", "veg", "soup", "extra")]
        if row["main"] and not any(others) and all(x in ("", "0", "0.0") for x in row["n"]):
            row["holiday"] = row["main"]
        days.append(row)
    if wrong:
        notes.append(f"{wrong[0]} 到 {wrong[-1]} 共 {len(wrong)} 天在 Excel 裡的年份不是 {ty}，已照標題改成 {ty}（星期對得上才可以用）")
    if not days:
        raise SystemExit(f"「{ws.title}」裡讀不到任何日期")
    ids = sorted({x["d"][:7] for x in days})
    y = int(ids[0][:4])
    mon = [int(x[5:]) for x in ids]
    if mt and tmon != mon:
        notes.append(f"標題寫 {mt[0]}，日期卻包含 {'、'.join(map(str, mon))} 月")
    return {"id": ids[0], "roc": f"{y-1911}年{'、'.join(map(str, mon))}月", "people": people, "note": foot, "days": days}


def cross_check(wb, mo):
    """拿同一份檔案裡的週食譜和線上月菜單，核對月菜單的菜名。"""
    out, by = [], {r["d"][5:]: r for r in mo["days"]}
    txt = lambda v: "" if v in (None, 0, "0") else re.sub(r"\s+", " ", str(v)).strip()
    rows = (("主食", "staple"), ("副食一", "main"), ("副食二", "side"), ("副食三", "veg"), ("湯", "soup"))
    for ws in wb.worksheets:
        lab = {}
        for r in range(1, min(ws.max_row, 60)+1):
            lab.setdefault(norm(ws.cell(r, 1).value), r)
        if ws.title.startswith("第") and "日期" in lab and "湯" in lab:
            for c in range(2, ws.max_column+1):
                d = ws.cell(lab["日期"], c).value
                day = by.get(d.strftime("%m-%d")) if isinstance(d, dt.datetime) else None
                for name, k in rows if day else ():
                    v = txt(ws.cell(lab[name], c).value) if name in lab else day[k]
                    if v != day[k]:
                        out.append(f"{d.month}/{d.day} {name}：月菜單是「{day[k]}」，{ws.title}食譜是「{v}」")
        elif norm(ws.title) == "線上月菜單":
            head = {norm(c.value): c.column for c in ws[1]}
            for r in range(2, ws.max_row+1):
                d = ws.cell(r, head.get("日期", 2)).value
                day = by.get(d.strftime("%m-%d")) if isinstance(d, dt.datetime) else None
                for name, k in (("主食一", "staple"), ("主菜", "main"), ("副菜一", "side"), ("湯品", "soup")) if day else ():
                    v = txt(ws.cell(r, head[name]).value) if name in head else day[k]
                    if v != day[k]:
                        out.append(f"{d.month}/{d.day} {name}：月菜單是「{day[k]}」，「線上月菜單」那張表是「{v}」")
    return out


def read_book(path):
    path = Path(path)
    text = path.suffix.lower() == ".txt"
    if not text and path.suffix.lower() != ".xlsx":
        path = convert(path, "xlsx")
    wb = from_text(path) if text else openpyxl.load_workbook(path, data_only=True)
    sheets = [ws for ws in wb.worksheets if header(ws)]
    if not sheets:
        raise SystemExit("找不到有「星期、主食、主菜」標題的工作表")
    ws = sheets[0]
    hr, names = header(ws)
    kc = next((c for n, c in names.items() if "熱量" in n), None)
    if not text and kc and all(ws.cell(r, kc).value is None for r in range(hr+1, hr+6)):
        wb = openpyxl.load_workbook(convert(path, "xlsx"), data_only=True)   # 公式沒有存結果，重算
        sheets = [w for w in wb.worksheets if header(w)]
    res = []
    for w in sheets:
        notes = []
        mo = read_sheet(w, notes)
        res.append((w.title, mo, notes + check(mo) + cross_check(wb, mo)))
    return res


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("excel")
    ap.add_argument("--write", action="store_true")
    ap.add_argument("--root", default=str(ROOT))
    a = ap.parse_args()
    root = Path(a.root)
    data = load(root/"data/menus.json")
    done = []
    known = {r["soup"] for m in data["months"] for r in m["days"] if r.get("sweet")}
    for title, mo, notes in read_book(a.excel):
        if a.excel.lower().endswith(".txt"):         # 文字檔沒有底色，照過去標過的甜湯名稱補上
            for r in mo["days"]:
                if r["soup"] in known:
                    r["sweet"] = True
                    notes.append(f"{int(r['d'][5:7])}/{int(r['d'][8:])} 「{r['soup']}」照以前的菜單標成甜湯色")
        print(f"工作表「{title}」→ {mo['roc']}，{len(mo['days'])} 天，人數 {mo['people']}")
        for x in mo["days"]:
            print("  ", x["d"][5:], "週"+x["wd"], x.get("holiday") or "｜".join(x[k] or "—" for k in DISH),
                  "" if x.get("holiday") else " ".join(x["n"]), "[甜湯色]" if x.get("sweet") else "")
        print("請確認：" if notes else "檢查：沒有發現問題")
        for n in notes:
            print("  -", n)
        old = next((m for m in data["months"] if m["id"] == mo["id"]), None)
        if old:
            print(f"  （會取代網頁上現有的 {mo['roc']}）")
        data["months"] = [m for m in data["months"] if m["id"] != mo["id"]] + [mo]
        done.append(mo["id"])
    if a.write:
        save(root/"data/menus.json", data)
        from render_png import render_all
        render_all(root, done)
        print("已寫入", root/"data/menus.json")
