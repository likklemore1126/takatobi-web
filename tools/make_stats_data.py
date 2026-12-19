#!/usr/bin/env python3
"""県ページの「基本データ」（面積・人口・人口密度）用データを作る。

元データ（tools/stats/raw/ に公式ファイルを加工せずに保存してある）：
  - T_1.23_2026.csv  タイ国家統計局（NSO）Statistical Yearbook Thailand 2026
                     Table 1.23 Area and Administration Zone by Region and Province（2025年12月31日時点）
                     https://www.nso.go.th/public/e-book/Statistical-Yearbook/SYB-2026_webPage/File_SYB/2026/1/T_1.23_2026.csv
  - T_1.5_2026.csv   同 Table 1.5 Population from Registration Record by Region, Province and Sex: 2025（住民登録人口）
                     https://www.nso.go.th/public/e-book/Statistical-Yearbook/SYB-2026_webPage/File_SYB/2026/1/T_1.5_2026.csv
  - R8_10_mencho.csv 国土地理院「全国都道府県市区町村別面積調」（令和8年10月1日時点の列を使う）
                     https://www.gsi.go.jp/KOKUJYOHO/MENCHO/backnumber/R8_10_mencho.csv

使い方（新しい統計年鑑・面積調が出た時だけ、raw のファイルを差し替えて実行する）：
  python3 tools/make_stats_data.py
  → tools/stats/thailand_province_stats.json を作り直す（build_guide.py が読む）

日本との比較（面積）の決め方：
  1. 面積がいちばん近い都道府県との差が±10%以内なら「◯◯県とほぼ同じ」
  2. そうでなければ、県庁所在地・政令指定都市・東京23区のうち面積がいちばん近い市との差が±10%以内なら「◯◯市（◯◯県）とほぼ同じ」
  3. どちらでもなければ、いちばん近い都道府県の何倍か（「約1.3倍」「約8割」）
"""
import csv
import json
import math
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
RAW = ROOT / "stats" / "raw"
OUT = ROOT / "stats" / "thailand_province_stats.json"
PROVINCES = ROOT.parent / "data" / "provinces.json"   # build_guide.py が作る（県ID・タイ語名の対応に使う）

AREA_CSV, POP_CSV, JP_CSV = "T_1.23_2026.csv", "T_1.5_2026.csv", "R8_10_mencho.csv"
JP_COL = "令和8年10月1日(k㎡)"


def read_csv(name):
    with open(RAW / name, encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f))


def nso_rows(name, value_col):
    """NSOの表から県の行（地域計・全国計を除く）を {タイ語の県名: 値} で返す。"""
    out = {}
    for r in read_csv(name):
        if len(r) <= value_col or not r[0] or not r[1] or r[0] == r[1]:
            continue
        try:
            v = float(r[value_col])
        except ValueError:
            continue
        out[r[1].strip()] = v
    return out


def jp_areas():
    rows = read_csv(JP_CSV)
    head = next(r for r in rows if r and r[0] == "標準地域コード")
    col = head.index(JP_COL)
    prefs, cities = [], []
    for r in rows[rows.index(head) + 1:]:
        if len(r) <= col or not r[col]:
            continue
        code, pref, gun, city = r[0].strip(), r[1].strip(), r[2].strip(), r[3].strip()
        area = float(r[col])
        if code and pref and not gun and not city:
            prefs.append({"name": pref, "area": area})
        elif pref == "東京都(区部)":
            cities.append({"name": "東京23区", "pref": "東京都", "area": area})
        elif code and city.endswith("市") and not city.startswith("("):
            cities.append({"name": city, "pref": pref, "area": area})
    if len(prefs) != 47:
        raise SystemExit(f"都道府県が47ではなく{len(prefs)}件です（{JP_CSV} の形式を確認）")
    return prefs, cities


# 比較に使う市：読者が場所を思い浮かべやすい県庁所在地・政令指定都市（＋東京23区）だけ
KNOWN_CITIES = set("""札幌市 青森市 盛岡市 仙台市 秋田市 山形市 福島市 水戸市 宇都宮市 前橋市 さいたま市 千葉市 横浜市 川崎市 相模原市
新潟市 富山市 金沢市 福井市 甲府市 長野市 岐阜市 静岡市 浜松市 名古屋市 津市 大津市 京都市 大阪市 堺市 神戸市 奈良市 和歌山市
鳥取市 松江市 岡山市 広島市 山口市 徳島市 高松市 松山市 高知市 福岡市 北九州市 佐賀市 長崎市 熊本市 大分市 宮崎市 鹿児島市 那覇市
東京23区""".split())


def nearest(items, area):
    return min(items, key=lambda x: abs(math.log(x["area"] / area)))


def jp_compare(area, prefs, cities):
    p = nearest(prefs, area)
    r = area / p["area"]
    if 0.9 <= r <= 1.1:
        return {"text": f"日本の{p['name']}とほぼ同じ広さ", "ref": p["name"], "ref_area": p["area"]}
    c = nearest([x for x in cities if x["name"] in KNOWN_CITIES], area)
    if 0.9 <= area / c["area"] <= 1.1:
        nm = c["name"] if c["name"] == "東京23区" else f"{c['name']}（{c['pref']}）"
        return {"text": f"日本の{nm}とほぼ同じ広さ", "ref": nm, "ref_area": c["area"]}
    if r > 1:
        t = f"日本の{p['name']}の約{r:.1f}倍の広さ"
    else:
        t = f"日本の{p['name']}の約{round(r * 10)}割の広さ"
    return {"text": t, "ref": p["name"], "ref_area": p["area"]}


def main():
    provs = json.load(open(PROVINCES, encoding="utf-8"))
    area = nso_rows(AREA_CSV, 2)
    pop = nso_rows(POP_CSV, 2)
    if len(area) != 77 or len(pop) != 77:
        raise SystemExit(f"県の数が77ではありません（面積{len(area)}・人口{len(pop)}）")
    prefs, cities = jp_areas()
    missing = [p["name_th"] for p in provs if p["name_th"] not in area or p["name_th"] not in pop]
    if missing:
        raise SystemExit("NSOの表に見つからない県名：" + "、".join(missing))
    rank_a = {k: i + 1 for i, k in enumerate(sorted(area, key=lambda k: -area[k]))}
    rank_p = {k: i + 1 for i, k in enumerate(sorted(pop, key=lambda k: -pop[k]))}
    dens = {k: pop[k] / area[k] for k in area}
    rank_d = {k: i + 1 for i, k in enumerate(sorted(dens, key=lambda k: -dens[k]))}
    out = {
        "sources": {
            "area": {"publisher": "タイ国家統計局（NSO）", "title": "Statistical Yearbook Thailand 2026 表1.23（県別の面積）",
                     "as_of": "2025年12月31日時点", "url": "https://www.nso.go.th/public/e-book/Statistical-Yearbook/SYB-2026_webPage/Page_SYB_EN.html",
                     "file": "https://www.nso.go.th/public/e-book/Statistical-Yearbook/SYB-2026_webPage/File_SYB/2026/1/T_1.23_2026.csv"},
            "population": {"publisher": "タイ国家統計局（NSO）", "title": "Statistical Yearbook Thailand 2026 表1.5（県別の住民登録人口）",
                           "as_of": "2025年（住民登録）", "url": "https://www.nso.go.th/public/e-book/Statistical-Yearbook/SYB-2026_webPage/Page_SYB_EN.html",
                           "file": "https://www.nso.go.th/public/e-book/Statistical-Yearbook/SYB-2026_webPage/File_SYB/2026/1/T_1.5_2026.csv"},
            "japan": {"publisher": "国土地理院", "title": "全国都道府県市区町村別面積調", "as_of": "令和8年10月1日時点",
                      "url": "https://www.gsi.go.jp/KOKUJYOHO/MENCHO-title.htm",
                      "file": "https://www.gsi.go.jp/KOKUJYOHO/MENCHO/backnumber/R8_10_mencho.csv"},
        },
        "count": 77,
        "provinces": {},
    }
    for p in provs:
        k = p["name_th"]
        out["provinces"][p["id"]] = {
            "name_ja": p["name_ja"],
            "area_km2": round(area[k], 3), "area_rank": rank_a[k],
            "population": int(pop[k]), "population_rank": rank_p[k],
            "density": round(dens[k], 1), "density_rank": rank_d[k],
            "jp": jp_compare(area[k], prefs, cities),
        }
    OUT.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"{OUT} を作成（{len(out['provinces'])}県）")


if __name__ == "__main__":
    sys.exit(main())
