#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
タイ観光ガイドの地図データを作る（県境・地域境のSVGパス）

  Natural Earth（パブリックドメイン）の県境データ  →  tools/map/thailand_map.json

使い方（地図データを作り直す時だけ。通常のサイト更新では不要）:
  curl -L -o ne.geojson https://raw.githubusercontent.com/nvkelso/natural-earth-vector/master/geojson/ne_10m_admin_1_states_provinces.geojson
  pip install shapely
  python3 tools/make_map_data.py ne.geojson [--provinces data/provinces.json]

- 県は ISO 3166-2 コード（TH-10 など）で data/provinces.json の県IDと対応させる
- 地域の外形は data/provinces.json の「region」で県をまとめて作る
- 出典: Natural Earth（https://www.naturalearthdata.com/ ／ パブリックドメイン）
"""
import argparse, json, math, os
from shapely.geometry import shape, MultiPolygon
from shapely.ops import unary_union
from shapely.affinity import affine_transform

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "map", "thailand_map.json")
H = 1000          # 地図の高さ（地図座標）
PAD = 10

def path(g, tol, min_area):
    g = g.simplify(tol, preserve_topology=True)
    out = []
    for p in (g.geoms if isinstance(g, MultiPolygon) else [g]):
        if p.area < min_area:
            continue
        for ring in [p.exterior, *p.interiors]:
            out.append("M" + "L".join(f"{x:.1f},{y:.1f}" for x, y in ring.coords) + "Z")
    return "".join(out)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("geojson")
    ap.add_argument("--provinces", default=os.path.join(HERE, "..", "data", "provinces.json"))
    a = ap.parse_args()
    provs = {p["id"]: p for p in json.load(open(a.provinces, encoding="utf-8"))}
    feats = [f for f in json.load(open(a.geojson, encoding="utf-8"))["features"] if f["properties"].get("adm0_a3") == "THA"]
    k = math.cos(math.radians(13))  # タイの中央付近の緯度で横方向を補正
    geo = {}
    for f in feats:
        pid = f["properties"]["iso_3166_2"]
        if pid not in provs:
            raise SystemExit(f"県IDが provinces.json にない: {pid}")
        geo[pid] = affine_transform(shape(f["geometry"]), [k, 0, 0, -1, 0, 0])
    missing = set(provs) - set(geo)
    if missing:
        raise SystemExit(f"地図データにない県: {sorted(missing)}")
    minx, miny, maxx, maxy = unary_union(list(geo.values())).bounds
    s = H / (maxy - miny)
    geo = {pid: affine_transform(g, [s, 0, 0, s, -minx * s + PAD, -miny * s + PAD]) for pid, g in geo.items()}
    regions = {}
    for pid in geo:
        regions.setdefault(provs[pid]["region"], []).append(pid)
    data = {
        "source": "Natural Earth 1:10m Admin 1 – States, Provinces（パブリックドメイン）",
        "vw": round((maxx - minx) * s + 2 * PAD), "vh": H + 2 * PAD,
        "provinces": {pid: {"d": path(g, 0.35, 0.5), "d_lo": path(g, 1.0, 4),
                            "rep": [round(v, 1) for v in g.representative_point().coords[0]],
                            "area": round(g.area, 1), "bbox": [round(v, 1) for v in g.bounds]}
                      for pid, g in sorted(geo.items())},
        "regions": {},
    }
    for r, ids in regions.items():
        g = unary_union([geo[i] for i in ids])
        data["regions"][r] = {"ids": sorted(ids), "d": path(g, 1.0, 4), "bbox": [round(v, 1) for v in g.bounds]}
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
    print(f"書き出し: {OUT}（{os.path.getsize(OUT)//1024}KB、県 {len(geo)}、地域 {len(regions)}）")

if __name__ == "__main__":
    main()
