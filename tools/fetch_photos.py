#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
採用済み写真を素材サイトから取得し、縮小して images/spots/<写真レコードID>.jpg に保存する。

  python3 tools/fetch_photos.py <Excelファイル> [--site <サイトのルート>] [--max 1600]

取得するのは「採用ステータス=採用」「ライセンス確認済み」「原典ページURLあり」「画像ファイルURLあり」の写真だけ。
既に保存済みのファイルは取得し直さない（--force で上書き）。
"""
import argparse, io, os, sys, urllib.request
import openpyxl
from PIL import Image

def s(v): return "" if v is None else str(v).strip()

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx"); ap.add_argument("--site", default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    ap.add_argument("--max", type=int, default=1600); ap.add_argument("--force", action="store_true")
    a = ap.parse_args()
    ws = openpyxl.load_workbook(a.xlsx, data_only=True)["10_写真素材台帳"]
    rows = list(ws.iter_rows(values_only=True)); head = [s(h) for h in rows[0]]
    out = os.path.join(a.site, "images", "spots"); os.makedirs(out, exist_ok=True)
    for r in rows[1:]:
        d = {head[i]: s(r[i]) for i in range(len(head))}
        pid = d.get("写真レコードID")
        if not pid: continue
        ok = (d["採用ステータス"] == "採用" and d["ライセンス確認"] and not d["ライセンス確認"].startswith("未")
              and d["写真掲載ページ（原典）"].startswith("http") and "/search/" not in d["写真掲載ページ（原典）"]
              and d["画像ファイルURL"].startswith("http"))
        if d.get("素材サイト","").startswith("TakaTobi"):
            print(f"own  {pid}（自分撮影：PC側で縮小・位置情報削除して images/spots/ に配置）"); continue
        if not ok:
            print(f"skip {pid}（公開条件を満たさない）"); continue
        dst = os.path.join(out, pid + ".jpg")
        if os.path.exists(dst) and not a.force:
            print(f"keep {pid}（保存済み）"); continue
        req = urllib.request.Request(d["画像ファイルURL"], headers={"User-Agent": "Mozilla/5.0 TakaTobi"})
        raw = urllib.request.urlopen(req, timeout=60).read()
        im = Image.open(io.BytesIO(raw)).convert("RGB")
        im.thumbnail((a.max, a.max), Image.LANCZOS)
        im.save(dst, "JPEG", quality=82, progressive=True)
        print(f"saved {pid} {im.size[0]}x{im.size[1]} {os.path.getsize(dst)//1024}KB")

if __name__ == "__main__":
    main()
