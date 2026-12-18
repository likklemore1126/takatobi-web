#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TakaTobi タイ観光ガイド ジェネレーター

  Excel（77県マスター）  →  data/*.json  →  thailand/ 以下の静的HTML

使い方:
  python3 tools/build_guide.py <Excelファイル> [--site <サイトのルート>]

ルール（指示書より）:
  - データはExcel→JSONで管理し、HTMLに直接書かない
  - 未入力の県・スポットは仮データで埋めない（存在するデータだけを出す）
  - 写真は「採用」かつライセンス確認済み・原典URLあり・画像ファイルありのものだけ公開
  - 原典ページURL（クレジット用）と画像ファイルURL（表示用）は別管理
"""
import argparse, datetime, html, json, os, re, sys

import openpyxl

# ===== 設定 =====================================================
# 写真の配信元。将来CDN（Cloudflare R2など）へ移す時はここだけ変える。
IMAGE_BASE = "/images/spots/"
FALLBACK_IMAGE = "/images/spots/noimage.svg"
GUIDE_ROOT = "thailand"          # 公開URL: https://takatobi.jp/thailand/
NOINDEX = True                    # サンプル期間中は検索エンジンに載せない
ADOPTED = "採用"                  # 公開してよい採用ステータス（完全一致）
OWN_SITE = "TakaTobi"             # 素材サイト欄がこれで始まる写真＝TAKA自身の撮影
TYPE_ORDER = ["寺院・文化", "自然・国立公園", "村・エコツーリズム", "市場・ショッピング", "街歩き・飲食・ショッピング"]

SHEETS = {
    "master": "01_77県マスター", "regions": "02_地域区分", "intro": "03_県別紹介",
    "spots": "04_観光スポット", "access": "05_アクセス", "stay": "06_宿泊・予約導線",
    "sources": "07_情報源台帳", "content": "08_公開・制作管理", "photos": "10_写真素材台帳",
}

# ===== Excel 読み込み ===========================================
def s(v):
    if v is None:
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()

def read_sheet(wb, name):
    ws = wb[name]
    rows = [r for r in ws.iter_rows(values_only=True)]
    head = [s(h) for h in rows[0]]
    out = []
    for r in rows[1:]:
        if not any(c is not None and s(c) for c in r):
            continue
        out.append({head[i]: s(r[i]) for i in range(len(head)) if head[i]})
    return out

def unset(v):
    """未確認・未設定・空欄 など、表示できない値か"""
    return (not v) or v.startswith("未確認") or v.startswith("未設定") or v.startswith("未選定") or v == "要確認"

def slugify(en):
    return re.sub(r"[^a-z0-9]+", "-", en.lower()).strip("-")

def split_ids(v):
    return [x.strip() for x in re.split(r"[;,、\s]+", v) if x.strip()]

SRC_ONLY = re.compile(r"^\s*SRC-[A-Z0-9-]+(\s*[;,、]\s*SRC-[A-Z0-9-]+)*\s*$")

def text_or_src(v, extra_src):
    """本文欄に情報源IDだけが入っている（列ずれ）場合は本文に出さず、情報源へ回す"""
    if v and SRC_ONLY.match(v):
        extra_src.extend(split_ids(v))
        return ""
    return v

BOOKING_NAMES = {
    "dticket.railway.co.th": "タイ国鉄（SRT）D-Ticket",
    "transport.co.th": "Transport Co.（長距離バス）",
    "busticket.in.th": "busticket.in.th（長距離バス）",
    "airportthai.co.th": "タイ空港公社（AOT）",
}

def booking_links(v):
    out = []
    for u in re.split(r"\s*;\s*", v or ""):
        u = u.strip()
        if not u.startswith("http"):
            continue
        host = re.sub(r"^https?://(www\.)?([^/]+).*", r"\2", u)
        out.append({"url": u, "name": BOOKING_NAMES.get(host, host)})
    return out

CC_DEEDS = {"CC BY-SA 4.0": "https://creativecommons.org/licenses/by-sa/4.0/deed.ja",
            "CC BY-SA 3.0": "https://creativecommons.org/licenses/by-sa/3.0/deed.ja",
            "CC BY 4.0": "https://creativecommons.org/licenses/by/4.0/deed.ja",
            "CC BY 3.0": "https://creativecommons.org/licenses/by/3.0/deed.ja",
            "CC BY-SA 2.0": "https://creativecommons.org/licenses/by-sa/2.0/deed.ja",
            "CC BY 2.0": "https://creativecommons.org/licenses/by/2.0/deed.ja"}

def license_short(v):
    for k in CC_DEEDS:
        if k in v:
            return k
    return ""

# ===== データ整形（→ JSON） =====================================
def build_data(xlsx, site):
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    T = {k: read_sheet(wb, v) for k, v in SHEETS.items()}
    warnings = []

    sources = {r["ソースID"]: {"id": r["ソースID"], "publisher": r["発行元"], "title": r["資料名"],
                               "url": r["URL"], "checked": r["確認日"]} for r in T["sources"]}

    # --- 写真：公開条件をすべて満たすものだけ ---
    photos = []
    for r in T["photos"]:
        pid = r["写真レコードID"]
        reasons = []
        own = r["素材サイト"].startswith(OWN_SITE)   # TAKA自身の写真（原典ページ・外部URLなし）
        if r["採用ステータス"] != ADOPTED: reasons.append("採用ステータス=" + (r["採用ステータス"] or "空欄"))
        if unset(r["ライセンス確認"]): reasons.append("ライセンス未確認")
        if not own and (not r["写真掲載ページ（原典）"].startswith("http") or "/search/" in r["写真掲載ページ（原典）"]):
            reasons.append("原典ページ未特定")
        if not own and not r["画像ファイルURL"].startswith("http"): reasons.append("画像ファイルURLなし")
        local = os.path.join(site, IMAGE_BASE.strip("/"), pid + ".jpg")
        if not reasons and not os.path.exists(local):
            reasons.append("画像ファイル未保存（tools/fetch_photos.py で取得）")
        if reasons:
            warnings.append(f"非公開: {pid}（{' / '.join(reasons)}）")
            continue
        w = h = None
        try:
            from PIL import Image
            with Image.open(local) as im:
                w, h = im.size
        except Exception:
            pass
        photos.append({
            "id": pid, "spot_id": r["紐づくスポットID"], "province_ja": r["県名"], "place": r["観光地名"], "title": r["写真タイトル"],
            "photographer": r["撮影者"], "site": r["素材サイト"], "license": r["ライセンス確認"],
            "license_short": license_short(r["ライセンス確認"]), "own": own,
            "source_page_url": r["写真掲載ページ（原典）"],     # 原典（クレジット・ライセンス確認用）
            "image_file_url": r["画像ファイルURL"],              # 素材サイト上の画像ファイル（取得元）
            "src": IMAGE_BASE + pid + ".jpg",                    # 表示用（自サイト配信）
            "width": w, "height": h, "checked": r["確認日"],
        })

    # --- スポット ---
    spots = []
    for r in T["spots"]:
        main_id = r["写真レコードID"]
        ph = [p for p in photos if p["spot_id"] == r["スポットID"]]
        ph.sort(key=lambda p: (p["id"] != main_id, p["id"]))   # 04の写真レコードID＝メイン
        for i, p in enumerate(ph):
            p["role"] = "main" if i == 0 else "sub"
        spots.append({
            "id": r["スポットID"], "province_id": r["県ID"], "name_ja": r["観光地名（日本語）"],
            "name_official": r["正式名称（英語/タイ語）"], "type": r["種別"], "area": r["所在地（郡・地区）"],
            "facts": r["概要（確認事実）"], "highlights": r["見どころ（編集要約）"],
            "official_url": r["公式URL"], "source_ids": split_ids(r["情報源ID"]),
            "fee_status": r["料金・営業時間確認日"], "status": r["公開状況"],
            "photo_ids": [p["id"] for p in ph],
        })

    # --- 県 ---
    intros = {r["県ID"]: r for r in T["intro"]}
    provinces = []
    for r in T["master"]:
        pid = r["ID参考"]
        p = {"id": pid, "name_en": r["英語名"], "name_th": r["タイ語名"], "name_ja": r["日本語名"],
             "region": r["TakaTobi地域区分"], "unit": r["行政単位"], "research": r["調査状況"],
             "slug": slugify(r["英語名"] if (not r.get("県紹介URL") or "/" in r["県紹介URL"] or ":" in r["県紹介URL"]) else r["県紹介URL"]),
             "has_page": False}
        it = intros.get(pid)
        psp = [x for x in spots if x["province_id"] == pid]
        if it and psp:
            p["has_page"] = True
            xs = []
            it = dict(it)
            for k in ("地理・自然", "歴史・文化", "食・特産品", "旅行の特徴（編集要約）", "おすすめ時期", "注意点"):
                before = it[k]
                it[k] = text_or_src(it[k], xs)
                if before and not it[k]:
                    warnings.append(f"列ずれ補正: {pid} の「{k}」に情報源IDだけが入っていたため本文から外し、情報源へ移動")
            prov_photo = next((ph for ph in photos if not ph["spot_id"] and ph["province_ja"] == r["日本語名"]), None)
            p.update({
                "photo_id": prov_photo["id"] if prov_photo else "",
                "title": it["紹介タイトル案"], "overview": it["県の概要（確認事実）"],
                "geography": it["地理・自然"], "history": it["歴史・文化"], "food": it["食・特産品"],
                "travel": it["旅行の特徴（編集要約）"], "season": it["おすすめ時期"], "notes": it["注意点"],
                "source_ids": [i for i in split_ids(it["根拠ソースID"]) + xs if i in sources],
                "updated": it["更新日"] if re.match(r"^\d{4}-\d{2}-\d{2}$", it["更新日"] or "") else "",
                "spot_ids": [x["id"] for x in psp],
                "access": [{"from": a["起点"], "mode": a["交通手段"], "route": a["主要ルート・乗降地点"],
                            "time": "" if unset(a["所要時間"]) else a["所要時間"],
                            "fare": "" if unset(a["運賃"]) else a["運賃"],
                            "booking": booking_links(a.get("予約先URL")),
                            "source_ids": split_ids(a["情報源ID"])}
                           for a in T["access"] if a["県ID"] == pid],
                "stay": [{"area": h["対象エリア/観光地"], "desc": h["宿泊エリア説明"],
                          "service": h["予約サービス"],
                          "url": "" if unset(h["アフィリエイトURL"]) else h["アフィリエイトURL"]}
                         for h in T["stay"] if h["県ID"] == pid],
                "related": [{"title": c["テーマ"], "media": c["媒体"], "url": c["公開URL"]}
                            for c in T["content"] if c["県ID"] == pid and c["公開URL"].startswith("http")],
            })
        provinces.append(p)

    # 地域区分シート：単位数が数字の行だけが地域（「合計」「注意」などの補足行は除外）
    regions = [{"name": r["地域区分"], "units": r["想定単位数"]} for r in T["regions"]
               if r["地域区分"] != "合計" and re.match(r"^\d+$", r["想定単位数"] or "")]

    data = {"provinces": provinces, "spots": spots, "photos": photos,
            "sources": list(sources.values()), "regions": regions}
    return data, warnings

# ===== HTML 部品 ================================================
E = lambda v: html.escape(v or "", quote=True)

def nl(v):
    return E(v).replace("\n", "<br>")

FONTS = ('<link rel="preconnect" href="https://fonts.googleapis.com">\n'
         '<link href="https://fonts.googleapis.com/css2?family=Cormorant+Garamond:wght@500;600&amp;'
         'family=Kanit:wght@400&amp;family=Shippori+Mincho:wght@600;800&amp;'
         'family=Zen+Kaku+Gothic+New:wght@400;500;700&amp;display=swap" rel="stylesheet">')

MENU = [("/#apps", "アプリ"), ("/#books", "Kindle本"), ("/#photos", "タイの写真"), ("/#about", "TakaTobiとは"),
        ("https://kankoutaishi.hatenablog.com/", "旅ブログ「勝手に観光大使w」"),
        ("https://www.instagram.com/likklemore_taka/", "Instagram"),
        ("https://www.threads.com/@takatobi_thailand", "Threads")]

def page(title, desc, body, crumbs, footer_html):
    menu = "".join(f'<a href="{h}" class="menu-link">{t}</a>' for h, t in MENU)
    bc = " <span>›</span> ".join(f'<a href="{h}">{E(t)}</a>' if h else f'<span aria-current="page">{E(t)}</span>'
                                for h, t in crumbs)
    robots = '<meta name="robots" content="noindex, nofollow">\n' if NOINDEX else ""
    return f'''<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
<title>{E(title)}</title>
<meta name="description" content="{E(desc)}">
{robots}<meta name="theme-color" content="#0E1424">
<link rel="icon" href="/images/favicon-192.png">
<link rel="apple-touch-icon" href="/images/apple-touch-icon.png">
{FONTS}
<link rel="stylesheet" href="/{GUIDE_ROOT}/guide.css">
</head>
<body>
<div class="g-page">
<header class="g-hdr">
  <a href="/" class="g-logo"><span class="g-logo-c"><img src="/images/brand-logo.png" alt="TakaTobi"></span><span class="g-logo-t">TakaTobi</span></a>
  <div class="g-menu">
    <button type="button" id="menuBtn" aria-label="メニュー" aria-expanded="false" aria-controls="siteMenu"><svg aria-hidden="true" width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><path id="menuIcon" d="M4 7h16M4 12h16M4 17h16"></path></svg></button>
    <nav id="siteMenu" aria-label="メニュー" style="display:none">{menu}</nav>
  </div>
</header>
<nav class="g-bc" aria-label="パンくずリスト">{bc}</nav>
<main>
{body}
</main>
{footer_html}
</div>
<script>
(function(){{
  var btn=document.getElementById('menuBtn'),nav=document.getElementById('siteMenu'),icon=document.getElementById('menuIcon');
  if(!btn||!nav)return;
  function set(o){{nav.style.display=o?'block':'none';btn.setAttribute('aria-expanded',o?'true':'false');icon.setAttribute('d',o?'M6 6l12 12M18 6L6 18':'M4 7h16M4 12h16M4 17h16');}}
  btn.addEventListener('click',function(e){{e.stopPropagation();set(nav.style.display==='none');}});
  document.addEventListener('click',function(e){{if(nav.style.display!=='none'&&!nav.contains(e.target))set(false);}});
  document.addEventListener('keydown',function(e){{if(e.key==='Escape')set(false);}});
}})();
// 写真が読み込めない時は代替画像に差し替え
document.querySelectorAll('img[data-fb]').forEach(function(im){{
  function fb(){{if(im.dataset.done)return;im.dataset.done=1;im.removeAttribute('srcset');im.src='{FALLBACK_IMAGE}';im.alt='写真準備中';im.closest('.g-ph')&&im.closest('.g-ph').classList.add('is-fb');}}
  im.addEventListener('error',fb);
  if(im.complete&&im.naturalWidth===0&&im.getAttribute('src'))fb();
}});
</script>
</body>
</html>
'''

def img_tag(p, cls, alt, eager=False):
    if not p:
        return (f'<img src="{FALLBACK_IMAGE}" alt="写真準備中" class="{cls}" width="1200" height="800">')
    wh = f' width="{p["width"]}" height="{p["height"]}"' if p.get("width") else ""
    load = 'fetchpriority="high"' if eager else 'loading="lazy"'
    return f'<img src="{E(p["src"])}" alt="{E(alt)}" class="{cls}"{wh} {load} decoding="async" data-fb>'

def credit(p, short=False):
    if not p:
        return ""
    if p.get("own"):
        if short:
            return f'<span class="g-credit">Photo: {E(p["photographer"])}</span>'
        return (f'<figcaption class="g-cap"><span class="g-cap-t">{E(p["title"])}</span>'
                f'<span class="g-cap-c">撮影：{E(p["photographer"])}（TakaTobi）</span></figcaption>')
    if short:
        lic = f' / {p["license_short"]}' if p.get("license_short") else ""
        return f'<span class="g-credit">Photo: {E(p["photographer"])} / {E(p["site"])}{lic}</span>'
    return (f'<figcaption class="g-cap"><span class="g-cap-t">{E(p["title"])}</span>'
            f'<span class="g-cap-c">撮影：{E(p["photographer"])}（{E(p["site"])}）</span>'
            + (f'<a class="g-cap-l" href="{CC_DEEDS[p["license_short"]]}" target="_blank" rel="noopener license">{p["license_short"]}</a>'
               if p.get("license_short") else "") +
            f'<a class="g-cap-l" href="{E(p["source_page_url"])}" target="_blank" rel="noopener">原典ページを見る ↗</a></figcaption>')

def src_list(ids, S):
    items, seen = [], set()
    for i in ids:
        x = S.get(i)
        if x and x["url"] not in seen:
            seen.add(x["url"])
            items.append(f'<li><a href="{E(x["url"])}" target="_blank" rel="noopener">{E(x["publisher"])}「{E(x["title"])}」</a>'
                         f'<span class="g-muted">（確認日 {E(x["checked"])}）</span></li>')
    return "".join(items)

def type_rank(t):
    return TYPE_ORDER.index(t) if t in TYPE_ORDER else 99

# ===== ページ生成 ===============================================
def build_pages(data, site, footer_html):
    P = {p["id"]: p for p in data["photos"]}
    S = {x["id"]: x for x in data["sources"]}
    SP = {x["id"]: x for x in data["spots"]}
    root = os.path.join(site, GUIDE_ROOT)
    written = []

    def write(rel, content):
        path = os.path.join(root, rel)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            f.write(content)
        written.append(os.path.relpath(path, site))

    def main_photo(spot):
        return P.get(spot["photo_ids"][0]) if spot["photo_ids"] else None

    # --- 地域ガイド（/thailand/） ---
    provs = data["provinces"]
    reg_html = []
    for rg in data["regions"]:
        members = [p for p in provs if p["region"] == rg["name"]]
        lis = []
        for p in members:
            if p["has_page"]:
                cover = P.get(p.get("photo_id"))
                for sid in ([] if cover else p["spot_ids"]):
                    cover = main_photo(SP[sid])
                    if cover: break
                thumb = f'<div class="g-ph g-ph-32">{img_tag(cover, "g-img", p["name_ja"])}</div>' if cover else ""
                lis.append(f'<a class="g-pcard{"" if cover else " g-pcard-np"}" href="/{GUIDE_ROOT}/{p["slug"]}/">{thumb}'
                           f'<div class="g-pcard-b"><span class="g-pcard-n">{E(p["name_ja"])}</span><span class="g-th">{E(p["name_th"])}</span>'
                           f'<span class="g-pcard-d">{E(p.get("title"))}</span></div></a>')
            else:
                lis.append(f'<span class="g-chip">{E(p["name_ja"])}<small>準備中</small></span>')
        inner = "".join(lis) if lis else '<p class="g-muted g-small">県ページを準備中です</p>'
        reg_html.append(f'<section class="g-region"><div class="g-region-h"><h2>{E(rg["name"])}</h2>'
                        f'<span class="g-muted g-small">{E(rg["units"])}都県</span></div><div class="g-region-b">{inner}</div></section>')
    pending = [p for p in provs if p["region"] not in [r["name"] for r in data["regions"]]]
    pend_html = ""
    if pending:
        chips = "".join(f'<span class="g-chip">{E(p["name_ja"])}</span>' for p in pending)
        pend_html = (f'<details class="g-pending"><summary>地域区分を照合中の都県（{len(pending)}）</summary>'
                     f'<div class="g-chips">{chips}</div></details>')
    body = f'''<section class="g-wrap g-intro">
  <p class="g-lbl">THAILAND TRAVEL GUIDE</p>
  <h1 class="g-h1">タイ77都県<br class="g-brm">観光ガイド</h1>
  <p class="g-lead">北部・東北部・中部・東部・西部・南部。地域ごとに、県の見どころと観光スポットを紹介します。</p>
</section>
<div class="g-wrap">{"".join(reg_html)}{pend_html}</div>'''
    write("index.html", page("タイ77都県 観光ガイド｜TakaTobi", "タイ77都県の観光スポットを地域別に紹介するTakaTobiの旅行ガイド。",
                             body, [("/", "TakaTobi"), (None, "タイ観光ガイド")], footer_html))

    # --- 県ページ・スポットページ ---
    for p in provs:
        if not p["has_page"]:
            continue
        spots = sorted([SP[i] for i in p["spot_ids"]], key=lambda x: (type_rank(x["type"]), x["id"]))
        hero_spot = next((x for x in sorted([SP[i] for i in p["spot_ids"]], key=lambda x: x["id"]) if x["photo_ids"]), None)
        hero = main_photo(hero_spot) if hero_spot else None
        hero_label = hero_spot["name_ja"] if hero_spot else p["name_ja"]
        if P.get(p.get("photo_id")):
            hero = P[p["photo_id"]]
            hero_label = hero.get("place") or p["name_ja"]
        cards = []
        for x in spots:
            mp = main_photo(x)
            n = len(x["photo_ids"])
            badge = f'<span class="g-count">写真 {n}</span>' if n > 1 else ""
            cards.append(f'<a class="g-scard" href="/{GUIDE_ROOT}/{p["slug"]}/{x["id"].lower()}/">'
                         f'<div class="g-ph g-ph-32">{img_tag(mp, "g-img", x["name_ja"])}{badge}</div>'
                         f'<div class="g-scard-b"><span class="g-tag">{E(x["type"])}</span>'
                         f'<h3>{E(x["name_ja"])}</h3><p>{E(x["highlights"])}</p></div></a>')
        info = [("地理・自然", p["geography"]), ("歴史・文化", p["history"]), ("食・特産品", p["food"]),
                ("旅のスタイル", p["travel"]), ("旅行の時期", p["season"]), ("注意点", p["notes"])]
        info_html = "".join(f'<div class="g-info"><h3>{E(h)}</h3><p>{nl(v)}</p></div>' for h, v in info if v)
        acc = "".join(f'<tr><th>{E(a["from"])}<br><span class="g-muted">{E(a["mode"])}</span></th>'
                      f'<td>{nl(a["route"])}<div class="g-muted g-small">所要時間：{E(a["time"]) or "要確認"} ／ 運賃：{E(a["fare"]) or "要確認"}</div>'
                      + ('<div class="g-book">' + "".join(f'<a href="{E(b["url"])}" target="_blank" rel="noopener">{E(b["name"])} ↗</a>' for b in a["booking"]) + '</div>' if a.get("booking") else "")
                      + '</td></tr>'
                      for a in p["access"])
        acc_html = (f'<section class="g-sec"><h2 class="g-h2">アクセス</h2><table class="g-tbl">{acc}</table>'
                    f'<p class="g-note">所要時間・運賃・便は変わります。旅行前に運行会社などの最新情報をご確認ください。</p></section>') if acc else ""
        stay = "".join(f'<div class="g-info"><h3>{E(h["area"])}</h3><p>{nl(h["desc"])}</p>'
                       + (f'<a class="g-btn" href="{E(h["url"])}" target="_blank" rel="sponsored noopener">{E(h["service"])}で宿を探す</a>' if h["url"] else "")
                       + '</div>' for h in p["stay"])
        stay_html = (f'<section class="g-sec"><h2 class="g-h2">泊まるエリアの目安</h2><div class="g-infos">{stay}</div>'
                     f'<p class="g-note">エリアの特徴をもとにした編集上の目安です。個別のホテルを評価・推薦するものではありません。</p></section>') if stay else ""
        rel = "".join(f'<li><a href="{E(c["url"])}" target="_blank" rel="noopener">{E(c["title"])}</a> <span class="g-muted">{E(c["media"])}</span></li>' for c in p["related"])
        rel_html = f'<section class="g-sec"><h2 class="g-h2">関連する記事・SNS</h2><ul class="g-list">{rel}</ul></section>' if rel else ""
        hero_html = (f'<figure class="g-hero"><div class="g-ph g-ph-hero">{img_tag(hero, "g-img", hero_label, eager=True)}</div>'
                     f'<span class="g-pill">{E(hero_label)}　{credit(hero, short=True)}</span></figure>') if hero else ""
        body = f'''{hero_html}
<section class="g-wrap g-intro g-intro-p">
  <p class="g-lbl">{E(p["region"])}　/　{E(p["name_en"].upper())}</p>
  <h1 class="g-h1">{E(p["name_ja"])}<span class="g-th g-th-l">{E(p["name_th"])}</span></h1>
  <p class="g-catch">{E(p["title"])}</p>
  <p class="g-lead">{nl(p["overview"])}</p>
</section>
<div class="g-wrap">
<section class="g-sec"><h2 class="g-h2">観光スポット</h2><div class="g-scards">{"".join(cards)}</div></section>
<section class="g-sec"><h2 class="g-h2">{E(p["name_ja"])}を知る</h2><div class="g-infos">{info_html}</div></section>
{acc_html}{stay_html}{rel_html}
<section class="g-sec g-srcs"><h2 class="g-h3">情報源</h2><ul class="g-list g-small">{src_list(p["source_ids"] + [i for a in p["access"] for i in a["source_ids"] if i not in p["source_ids"]], S)}</ul>
{f'<p class="g-muted g-small">最終更新：{E(p["updated"])}</p>' if p["updated"] else ""}</section>
</div>'''
        write(f'{p["slug"]}/index.html', page(f'{p["name_ja"]}の観光ガイド｜TakaTobi', p["title"], body,
                                              [("/", "TakaTobi"), (f"/{GUIDE_ROOT}/", "タイ観光ガイド"), (None, p["name_ja"])], footer_html))

        for x in spots:
            ph = [P[i] for i in x["photo_ids"]]
            if ph:
                figs = "".join(f'<figure class="g-fig {"g-fig-main" if q["role"] == "main" else "g-fig-sub"}">'
                               f'<div class="g-ph g-ph-fit">{img_tag(q, "g-img-fit", q["title"], eager=(q["role"] == "main"))}</div>{credit(q)}</figure>'
                               for q in ph)
                gal = f'<div class="g-gal">{figs}</div>'
            else:
                gal = f'<div class="g-gal"><figure class="g-fig g-fig-main"><div class="g-ph g-ph-fit is-fb">{img_tag(None, "g-img-fit", "")}</div></figure></div>'
            others = "".join(f'<a class="g-mini" href="/{GUIDE_ROOT}/{p["slug"]}/{o["id"].lower()}/"><div class="g-ph g-ph-32">{img_tag(main_photo(o), "g-img", o["name_ja"])}</div><span>{E(o["name_ja"])}</span></a>'
                             for o in spots if o["id"] != x["id"])
            fee = '<p class="g-note">料金・営業時間・開催日は変わることがあります。訪問前に公式情報で最新の内容をご確認ください。</p>'
            olabel = "公式観光情報（TAT）を見る" if "tourismthailand.org" in x["official_url"] else "公式情報を見る"
            official = f'<a class="g-btn" href="{E(x["official_url"])}" target="_blank" rel="noopener">{olabel} ↗</a>' if x["official_url"].startswith("http") else ""
            body = f'''<div class="g-wrap g-spot">
<p class="g-lbl">{E(p["name_ja"])}　/　{E(x["type"])}</p>
<h1 class="g-h1 g-h1-s">{E(x["name_ja"])}</h1>
<p class="g-official">{E(x["name_official"])}</p>
{gal}
<section class="g-sec"><div class="g-infos">
<div class="g-info"><h3>概要</h3><p>{nl(x["facts"])}</p></div>
<div class="g-info"><h3>見どころ</h3><p>{nl(x["highlights"])}</p></div>
<div class="g-info"><h3>所在地</h3><p>{E(x["area"])}</p></div>
</div>{fee}{official}</section>
<section class="g-sec"><h2 class="g-h2">{E(p["name_ja"])}のほかのスポット</h2><div class="g-minis">{others}</div>
<p class="g-back"><a href="/{GUIDE_ROOT}/{p["slug"]}/">← {E(p["name_ja"])}の観光ガイドへ</a></p></section>
<section class="g-sec g-srcs"><h2 class="g-h3">情報源</h2><ul class="g-list g-small">{src_list(x["source_ids"], S)}</ul></section>
</div>'''
            write(f'{p["slug"]}/{x["id"].lower()}/index.html',
                  page(f'{x["name_ja"]}（{p["name_ja"]}）｜TakaTobi', x["highlights"], body,
                       [("/", "TakaTobi"), (f"/{GUIDE_ROOT}/", "タイ観光ガイド"), (f"/{GUIDE_ROOT}/{p['slug']}/", p["name_ja"]), (None, x["name_ja"])],
                       footer_html))
    return written

# ===== main =====================================================
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--site", default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    a = ap.parse_args()
    site = os.path.abspath(a.site)

    data, warnings = build_data(a.xlsx, site)
    os.makedirs(os.path.join(site, "data"), exist_ok=True)
    for k in ("provinces", "spots", "photos", "sources", "regions"):
        with open(os.path.join(site, "data", f"{k}.json"), "w", encoding="utf-8") as f:
            json.dump(data[k], f, ensure_ascii=False, indent=1)

    # フッターはトップページ（index.html）と同じものを毎回そのまま使う（デザインの二重管理を防ぐ）
    with open(os.path.join(site, "index.html"), encoding="utf-8") as f:
        m = re.search(r"<footer[\s\S]*?</footer>", f.read())
    footer_html = m.group(0)
    written = build_pages(data, site, footer_html)

    print(f"県ページ: {sum(p['has_page'] for p in data['provinces'])} / 都県マスター: {len(data['provinces'])}")
    print(f"スポット: {len(data['spots'])} / 公開写真: {len(data['photos'])}")
    for w in warnings:
        print("  " + w)
    print("生成:", *written, sep="\n  ")

if __name__ == "__main__":
    main()
