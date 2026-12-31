#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""依 data/menus.json 產生每月菜單圖片（和原本貼在協作平台的表格同一種格式）。
需要 weasyprint、pdftoppm 與 Noto Sans CJK 字型。用法：python3 tools/render_png.py"""
import datetime as dt
import html
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from menu_core import DISH, NUT, load  # noqa: E402

CSS = """
@page{size:1760px %dpx;margin:0}
body{margin:0;padding:22px 24px;font-family:'Noto Sans CJK TC';color:#1c2b2a;background:#fff;width:1712px}
h1{font-size:30px;margin:0 0 12px;text-align:center;font-weight:700;position:relative}
h1 span{position:absolute;right:0;top:6px;font-size:20px;font-weight:400}
table{border-collapse:collapse;width:100%%;table-layout:fixed}
th,td{border:1px solid #9aa8a6;text-align:center;font-size:20px;height:37px;padding:0 3px;line-height:1.15}
th{background:#e8f1ef;font-weight:700;height:54px}th.s{font-size:14px}
td.n{font-size:17px;font-variant-numeric:tabular-nums}td.d{font-weight:700}
tr.w td{border-top:3px solid #33514d}
.org{background:#dff0d3}.sweet{background:#fbdfc9}.off{background:#f1f1ee;color:#5b6664}
p{margin:12px 0 0;font-size:19px}
"""
W = [82, 74, 100, 176, 234, 122, 188, 112] + [62]*10


def page(mo):
    e = html.escape
    rows, last = [], None
    for r in mo["days"]:
        d = dt.date.fromisoformat(r["d"])
        wk = d.isocalendar()[1]
        cls = ' class="w"' if last is not None and wk != last else ""
        last = wk
        c = [f'<td class="d">{d.month}/{d.day}</td><td>週{r["wd"]}</td>']
        if r.get("holiday"):
            c.append(f'<td class="off" colspan="16">{e(r["holiday"])}</td>')
        else:
            for k in DISH:
                k2 = "org" if k == "veg" and "有機" in r[k] else "sweet" if k == "soup" and r.get("sweet") else ""
                c.append(f'<td class="{k2}">{e(r[k])}</td>')
            c += [f'<td class="n">{e(x)}</td>' for x in r["n"]]
        rows.append(f"<tr{cls}>{''.join(c)}</tr>")
    head = "".join(f"<th>{x}</th>" for x in ["日期", "星期", "主食", "主菜", "副菜", "青菜", "湯", "水果"])
    head += "".join(f'<th class="s">{x.replace("(", "<br>(")}</th>' for x in NUT)
    h = 22*2 + 60 + 58 + 39*len(rows) + 60
    cols = "".join(f'<col style="width:{w}px">' for w in W)
    ppl = f'<span>人數 {e(str(mo["people"]))}</span>' if mo.get("people") else ""
    return (f'<meta charset="utf-8"><style>{CSS % h}</style><h1>屏東縣車城國民小學{mo["roc"]} 學生午餐菜單{ppl}</h1>'
            f'<table>{cols}<tr>{head}</tr>{"".join(rows)}</table><p>{e(mo.get("note", ""))}</p>')


def render_all(root, only=None):
    import weasyprint
    root = Path(root)
    (root/"images").mkdir(exist_ok=True)
    for mo in load(root/"data/menus.json")["months"]:
        if only and mo["id"] not in only:
            continue
        with tempfile.TemporaryDirectory() as t:
            pdf = Path(t)/"a.pdf"
            doc = weasyprint.HTML(string=page(mo)).render()
            assert len(doc.pages) == 1, "圖片超過一頁"
            doc.write_pdf(pdf)
            subprocess.run(["pdftoppm", "-png", "-singlefile", "-r", "96", str(pdf), str(root/"images"/mo["id"])], check=True)


if __name__ == "__main__":
    render_all(Path(__file__).resolve().parent.parent)
