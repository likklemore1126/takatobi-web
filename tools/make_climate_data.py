#!/usr/bin/env python3
"""県ページの「気候（月別の平均）」グラフ用データを作る。

元データ：WMO（世界気象機関）気候平年値 1991〜2020年（タイ気象局が提出した公式値）
  https://www.nodc.noaa.gov/archive/arc0216/0253808/6.6/data/0-data/Region-2-WMO-Normals-9120/Thailand/CSV/
  同じ値はタイ気象局の「Climatological data for the period 1991-2020」にも載っている
  https://ubonmet.tmd.go.th/files/MetInfo/climate_normal.pdf

使い方（平年値は10年ごとにしか変わらないので、普段は実行しなくてよい）：
  python3 tools/make_climate_data.py
  → tools/climate/thailand_climate_normals.json を作り直す（build_guide.py が読む）

県と観測所の対応（PROVINCE_STATION）の決め方：
  1. 県内に観測所があれば、県内で県都にいちばん近い観測所
  2. 県内に無ければ、県都にいちばん近い観測所
  3. 例外：パッタルン（TH-93）は山脈の反対側のトラン空港ではなく、同じ東側のソンクラー
  沖合・島の観測所（Pilot Station、シーチャン島）と、バンコク港（バンコク都内で重複）は使わない。
  距離は県都（Natural Earth の県庁所在地）から観測所までの直線距離。県都から15kmを超える場合はページに距離を出す。
  まだ公開していない地域は、公開するときに対応が妥当か確認すること。
"""
import csv
import io
import json
import re
import sys
import urllib.request
from pathlib import Path

BASE = "https://www.nodc.noaa.gov/archive/arc0216/0253808/6.6/data/0-data/Region-2-WMO-Normals-9120/Thailand/CSV/"
OUT = Path(__file__).resolve().parent / "climate" / "thailand_climate_normals.json"

STATIONS = {  # WMO番号: (日本語名, 観測所がある県のID)
    "48300": ("メーホンソーン", "TH-58"),
    "48303": ("チェンライ", "TH-57"),
    "48310": ("パヤオ", "TH-56"),
    "48327": ("チェンマイ", "TH-50"),
    "48328": ("ランパーン", "TH-52"),
    "48329": ("ラムプーン", "TH-51"),
    "48330": ("プレー", "TH-54"),
    "48331": ("ナーン", "TH-55"),
    "48351": ("ウッタラディット", "TH-53"),
    "48352": ("ノーンカーイ", "TH-43"),
    "48353": ("ルーイ", "TH-42"),
    "48354": ("ウドーンターニー", "TH-41"),
    "48356": ("サコンナコーン", "TH-47"),
    "48357": ("ナコーンパノム", "TH-48"),
    "48376": ("ターク", "TH-63"),
    "48378": ("ピッサヌローク", "TH-65"),
    "48379": ("ペッチャブーン", "TH-67"),
    "48380": ("カムペーンペット", "TH-62"),
    "48381": ("コーンケーン", "TH-40"),
    "48382": ("マハーサーラカーム", "TH-44"),
    "48383": ("ムクダーハーン", "TH-49"),
    "48390": ("カーラシン", "TH-46"),
    "48400": ("ナコーンサワン", "TH-60"),
    "48403": ("チャイヤプーム", "TH-36"),
    "48405": ("ローイエット", "TH-45"),
    "48407": ("ウボンラーチャターニー", "TH-34"),
    "48425": ("スパンブリー", "TH-72"),
    "48426": ("ロッブリー", "TH-16"),
    "48430": ("プラーチーンブリー", "TH-25"),
    "48431": ("ナコーンラーチャシーマー", "TH-30"),
    "48432": ("スリン", "TH-32"),
    "48436": ("ナーンローン", "TH-31"),
    "48450": ("カンチャナブリー", "TH-71"),
    "48455": ("バンコク", "TH-10"),
    "48456": ("ドンムアン空港", "TH-10"),
    "48459": ("チョンブリー", "TH-20"),
    "48462": ("アランヤプラテート", "TH-27"),
    "48465": ("ペッチャブリー", "TH-76"),
    "48478": ("ラヨーン", "TH-21"),
    "48480": ("チャンタブリー", "TH-22"),
    "48500": ("プラチュアップキーリーカン", "TH-77"),
    "48501": ("トラート", "TH-23"),
    "48517": ("チュンポーン", "TH-86"),
    "48532": ("ラノーン", "TH-85"),
    "48551": ("スラートターニー", "TH-84"),
    "48552": ("ナコーンシータンマラート", "TH-80"),
    "48561": ("タクアパー", "TH-82"),
    "48564": ("プーケット", "TH-83"),
    "48566": ("ランタ島", "TH-81"),
    "48567": ("トラン空港", "TH-92"),
    "48568": ("ソンクラー", "TH-90"),
    "48570": ("サトゥーン", "TH-91"),
    "48580": ("パッタニー空港", "TH-94"),
    "48583": ("ナラーティワート", "TH-96"),
}
PROVINCE_STATION = {  # 県ID: (WMO番号, 県都から観測所までの距離km)
    "TH-10": ("48455", 6),
    "TH-11": ("48455", 14),
    "TH-12": ("48455", 15),
    "TH-13": ("48456", 13),
    "TH-14": ("48425", 48),
    "TH-15": ("48426", 31),
    "TH-16": ("48426", 1),
    "TH-17": ("48426", 26),
    "TH-18": ("48400", 55),
    "TH-19": ("48426", 40),
    "TH-20": ("48459", 4),
    "TH-21": ("48478", 8),
    "TH-22": ("48480", 2),
    "TH-23": ("48501", 66),
    "TH-24": ("48459", 36),
    "TH-25": ("48430", 1),
    "TH-26": ("48430", 23),
    "TH-27": ("48462", 57),
    "TH-30": ("48431", 4),
    "TH-31": ("48436", 58),
    "TH-32": ("48432", 1),
    "TH-33": ("48407", 59),
    "TH-34": ("48407", 4),
    "TH-35": ("48405", 51),
    "TH-36": ("48403", 1),
    "TH-37": ("48407", 72),
    "TH-38": ("48352", 110),
    "TH-39": ("48354", 43),
    "TH-40": ("48381", 6),
    "TH-41": ("48354", 3),
    "TH-42": ("48353", 5),
    "TH-43": ("48352", 1),
    "TH-44": ("48382", 26),
    "TH-45": ("48405", 10),
    "TH-46": ("48390", 14),
    "TH-47": ("48356", 3),
    "TH-48": ("48357", 2),
    "TH-49": ("48383", 1),
    "TH-50": ("48327", 3),
    "TH-51": ("48329", 8),
    "TH-52": ("48328", 4),
    "TH-53": ("48351", 2),
    "TH-54": ("48330", 2),
    "TH-55": ("48331", 1),
    "TH-56": ("48310", 4),
    "TH-57": ("48303", 8),
    "TH-58": ("48300", 1),
    "TH-60": ("48400", 7),
    "TH-61": ("48400", 34),
    "TH-62": ("48380", 2),
    "TH-63": ("48376", 2),
    "TH-64": ("48378", 61),
    "TH-65": ("48378", 4),
    "TH-66": ("48378", 40),
    "TH-67": ("48379", 2),
    "TH-70": ("48450", 62),
    "TH-71": ("48450", 2),
    "TH-72": ("48425", 1),
    "TH-73": ("48455", 55),
    "TH-74": ("48455", 37),
    "TH-75": ("48465", 46),
    "TH-76": ("48465", 18),
    "TH-77": ("48500", 5),
    "TH-80": ("48552", 16),
    "TH-81": ("48566", 60),
    "TH-82": ("48561", 40),
    "TH-83": ("48564", 2),
    "TH-84": ("48551", 21),
    "TH-85": ("48532", 3),
    "TH-86": ("48517", 2),
    "TH-90": ("48568", 6),
    "TH-91": ("48570", 4),
    "TH-92": ("48567", 5),
    "TH-93": ("48568", 75),
    "TH-94": ("48580", 14),
    "TH-95": ("48580", 30),
    "TH-96": ("48583", 2),
}


def fetch(url):
    req = urllib.request.Request(url, headers={"User-Agent": "takatobi-guide-builder"})
    with urllib.request.urlopen(req, timeout=120) as r:
        return r.read().decode("utf-8-sig", errors="replace")


def dms(s):
    d, m, sec, h = s.split("|")
    v = float(d) + float(m) / 60 + float(sec) / 3600
    return round(-v if h in "SW" else v, 4)


def parse(text):
    rows = list(csv.reader(io.StringIO(text)))
    st = {}
    for i, r in enumerate(rows):
        if r and r[0] == "Station_Name":
            st["name_en"] = r[1].strip()
        if r and r[0] == "WMO_Number" and len(r) > 1 and r[1] == "Latitude":
            x = rows[i + 1]
            st["lat"], st["lon"] = dms(x[1]), dms(x[2])
        # 1=降水量（合計）、5=日平均気温（平均）
        if len(r) > 16 and r[0].isdigit() and (r[1], r[2]) in (("1", "Sum"), ("5", "Mean")):
            vals = [float(v) for v in r[4:16]]
            st["rain_mm" if r[1] == "1" else "temp_c"] = [round(v, 1) for v in vals]
    if "rain_mm" not in st or "temp_c" not in st:
        raise SystemExit("降水量か平均気温が見つかりません")
    return st


def main():
    index = fetch(BASE)
    files = {m.group(2): m.group(1) for m in re.finditer(r'href="(([A-Za-z]+)_\d{5}\.csv)"', index)}
    files = {re.search(r"_(\d{5})\.csv", f).group(1): f for f in set(files.values())}
    stations = {}
    for wmo, (ja, pid) in STATIONS.items():
        if wmo not in files:
            raise SystemExit(f"観測所 {wmo} のCSVが見つかりません")
        st = parse(fetch(BASE + files[wmo]))
        stations[wmo] = {"name_ja": ja, "province_id": pid, **st, "csv": files[wmo]}
        print(wmo, ja, sum(st["rain_mm"]).__round__(1), "mm")
    data = {
        "source": "WMO Climatological Standard Normals 1991-2020（タイ気象局）",
        "source_url": BASE,
        "period": "1991-2020",
        "stations": stations,
        "provinces": {pid: {"station": w, "distance_km": d} for pid, (w, d) in PROVINCE_STATION.items()},
    }
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(json.dumps(data, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    print("書き出し:", OUT, f"（観測所 {len(stations)}・県 {len(PROVINCE_STATION)}）")


if __name__ == "__main__":
    main()
