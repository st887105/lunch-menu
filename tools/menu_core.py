# -*- coding: utf-8 -*-
"""午餐菜單共用函式：讀寫 menus.json、數字格式、內容檢查。"""
import datetime as dt
import json
import re
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

WD = "一二三四五六日"
DISH = ["staple", "main", "side", "veg", "soup", "extra"]
DISH_NAME = dict(zip(DISH, ["主食", "主菜", "副菜", "青菜", "湯", "水果"]))
NUT = ["全穀雜糧類(份)", "豆魚蛋肉類(份)", "蔬菜類(份)", "油脂與堅果類(份)", "水果類(份)",
       "乳品類(份)", "熱量(大卡)", "醣類(g)", "蛋白質(g)", "脂肪(g)"]


def fmt(v, i):
    """依 Excel 畫面上的樣子顯示：份數一位小數、熱量整數、公克數最多兩位。"""
    if v is None or v == "":
        return ""
    try:
        d = Decimal(str(round(float(str(v).strip()), 6)))
    except ValueError:
        return str(v).strip()
    q = Decimal("0.1") if i < 6 else Decimal("1") if i == 6 else Decimal("0.01")
    d = d.quantize(q, ROUND_HALF_UP)
    s = str(d)
    return s.rstrip("0").rstrip(".") if i > 6 and "." in s else s


def check(month):
    """回傳要請人確認的事項；不更動任何內容。"""
    out, seen = [], set()
    for r in month["days"]:
        d = dt.date.fromisoformat(r["d"])
        tag = f"{d.month}/{d.day}"
        if d in seen:
            out.append(f"{tag} 出現兩次")
        seen.add(d)
        if r["wd"] != WD[d.weekday()]:
            out.append(f"{tag} 寫週{r['wd']}，日曆上是週{WD[d.weekday()]}")
        if r.get("holiday"):
            continue
        for k in ("staple", "main", "side"):
            if not r[k]:
                out.append(f"{tag} 沒有{DISH_NAME[k]}")
        for k in DISH:
            if re.search(r"#REF|#N/A|#VALUE|#NAME|\?|�", r[k]) or r[k] == "0":
                out.append(f"{tag} {DISH_NAME[k]}是「{r[k]}」，看起來是公式錯誤")
        try:
            a = [float(x) for x in r["n"]]
        except ValueError:
            out.append(f"{tag} 營養數字有空白或不是數字：{r['n']}")
            continue
        g, p, v, o, f, k = a[:6]
        want = [g*70+p*75+v*25+o*45+f*60+k*120, g*15+v*5+f*15+k*12, g*2+p*7+v+k*8, p*5+o*5+k*4]
        tol = [9.6, 1.1, .55, .56]          # 份數只顯示一位小數所造成的最大誤差
        for i in range(4):
            if abs(want[i]-a[6+i]) > tol[i]:
                out.append(f"{tag} {NUT[6+i]}寫 {r['n'][6+i]}，用份數算約 {want[i]:.1f}")
        food = "、".join(r[x] for x in DISH)
        if bool(re.search("水果(?!果凍)", food)) != (f > 0):
            out.append(f"{tag} 水果欄是「{r['extra'] or '空白'}」，水果類份數是 {r['n'][4]}")
        if bool(re.search("鮮奶|牛奶|優酪乳|保久乳", food)) != (k > 0):
            out.append(f"{tag} 水果欄是「{r['extra'] or '空白'}」，乳品類份數是 {r['n'][5]}")
    run, d = [], min(seen)
    while d <= max(seen):
        if d.weekday() < 5 and d not in seen:
            run.append(d)
        elif d in seen and run:
            a, b = run[0], run[-1]
            out.append(f"{a.month}/{a.day}（週{WD[a.weekday()]}）菜單裡沒有這一天" if a == b else
                       f"{a.month}/{a.day} 到 {b.month}/{b.day} 共 {len(run)} 個上課日沒有菜單")
            run = []
        d += dt.timedelta(1)
    return out


def load(path):
    p = Path(path)
    return json.loads(p.read_text("utf-8")) if p.exists() else {"updated": "", "months": []}


def save(path, data):
    data["months"].sort(key=lambda x: x["id"], reverse=True)
    tz = dt.timezone(dt.timedelta(hours=8))
    data["updated"] = dt.datetime.now(tz).strftime("%Y-%m-%d")
    lines = ['{', f' "updated": {json.dumps(data["updated"])},', ' "months": [']
    for i, mo in enumerate(data["months"]):
        head = json.dumps({k: v for k, v in mo.items() if k != "days"}, ensure_ascii=False)
        lines.append("  " + head[:-1] + ', "days": [')
        lines.append(",\n".join("   " + json.dumps(d, ensure_ascii=False) for d in mo["days"]))
        lines.append("  ]}" + ("," if i < len(data["months"])-1 else ""))
    lines += [" ]", "}"]
    Path(path).write_text("\n".join(lines) + "\n", "utf-8")
