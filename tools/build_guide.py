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
import argparse, base64, datetime, html, itertools, json, math, os, re, sys, urllib.parse

import openpyxl

SITE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# ===== 設定 =====================================================
# 写真の配信元。将来CDN（Cloudflare R2など）へ移す時はここだけ変える。
IMAGE_BASE = "/images/spots/"
FALLBACK_IMAGE = "/images/spots/noimage.svg"
GUIDE_ROOT = "thailand"          # 公開URL: https://takatobi.jp/thailand/
SITE_URL = "https://takatobi.jp"  # 共有用の表示（OGP）・正式なURL・サイトマップに使う
GA_ID = "G-EVCQVTN3MD"          # GA4の測定ID（G-で始まる）。トップを含む全ページに入る。GA4の「TakaTobi」アカウントの「TakaTobi HP」。空にして作り直すと計測が止まる

def _css_version():
    """guide.css の中身から短い版番号を作る。CSSを直すと番号が変わり、ブラウザが古いCSSを使い続けなくなる。"""
    import hashlib
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", GUIDE_ROOT, "guide.css")
    try:
        with open(p, "rb") as f:
            return hashlib.md5(f.read()).hexdigest()[:8]
    except OSError:
        return datetime.date.today().strftime("%Y%m%d")

CSS_VER = _css_version()
NOINDEX = False                   # True にすると全ページに「検索結果に出さない」指示を入れる（2026-12-21 公開）
ADOPTED = "採用"                  # 公開してよい採用ステータス（完全一致）
OWN_SITE = "TakaTobi"             # 素材サイト欄がこれで始まる写真＝TAKA自身の撮影
TYPE_ORDER = ["寺院・文化", "自然・国立公園", "村・エコツーリズム", "市場・ショッピング", "街歩き・飲食・ショッピング"]

SHEETS = {
    "master": "01_77県マスター", "regions": "02_地域区分", "intro": "03_県別紹介",
    "spots": "04_観光スポット", "access": "05_アクセス", "stay": "06_宿泊・予約導線",
    "sources": "07_情報源台帳", "content": "08_公開・制作管理", "photos": "10_写真素材台帳",
    "events": "13_イベント", "booking": "14_予約リンク",
}
OPTIONAL_SHEETS = {"events", "booking"}   # 無くても動くシート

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

def vague(v):
    """所要時間・運賃の欄で、中身のない値（未確認・要確認・「〜により異なる」など）か"""
    return unset(v) or "要確認" in v or bool(re.search(r"により(大きく)?異なる$", v))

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
    T = {k: (read_sheet(wb, v) if v in wb.sheetnames or k not in OPTIONAL_SHEETS else []) for k, v in SHEETS.items()}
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
            # 任意の項目（書いてある時だけデータとページに出す）
            **{k: r[c] for k, c in (("access", "行き方"), ("duration", "所要時間の目安"), ("tips", "服装・注意点"), ("details", "くわしい見どころ"),
                                      ("visit", "訪問体験（Tak@）"), ("visit_when", "訪問体験の時期"),
                                      ("blog_title", "ブログ記事名"), ("blog_url", "ブログ記事URL"), ("map_query", "地図検索語"), ("map_ftid", "GoogleマップID"),
                                      ("price", "料金・時間の目安"), ("price_when", "料金・時間の確認時期"), ("ig_url", "インスタ投稿URL")) if r.get(c)},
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
                            "to": a.get("到着地（表示）") or re.sub(r"都$", "", a["県名"] or ""),
                            "note": a.get("起点の補足") or "",
                            "time": "" if vague(a["所要時間"]) else a["所要時間"],
                            "fare": "" if vague(a["運賃"]) else a["運賃"],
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

    booking, events = build_events(T, provinces, sources, {x["id"] for x in spots}, warnings)
    # イベントの写真：写真台帳で「紐づくスポットID」にイベントIDを入れた写真（祭りの写真）。
    # 無ければ、関連スポット（会場）の写真。どちらも無ければ写真なし
    SPD = {x["id"]: x for x in spots}
    for e in events:
        own = sorted([p for p in photos if p["spot_id"] == e["id"]], key=lambda p: p["id"])
        venue = next((SPD[x]["photo_ids"][0] for x in e["spot_ids"] if SPD[x]["photo_ids"]), "")
        e["photo_id"] = own[0]["id"] if own else venue
    data = {"provinces": provinces, "spots": spots, "photos": photos,
            "sources": list(sources.values()), "regions": regions, "events": events, "booking": booking}
    return data, warnings

# ===== HTML 部品 ================================================
E = lambda v: html.escape(v or "", quote=True)

def nl(v):
    return E(v).replace("\n", "<br>")

FONTS = ('<link rel="preconnect" href="https://fonts.googleapis.com">\n'
         '<link href="https://fonts.googleapis.com/css2?family=Cormorant+Garamond:wght@500;600&amp;'
         'family=Kanit:wght@400&amp;family=Shippori+Mincho:wght@600;800&amp;'
         'family=Zen+Kaku+Gothic+New:wght@400;500;700&amp;display=swap" rel="stylesheet">')

MENU = [("/", "トップ"), ("/thailand/", "タイ77都県 観光ガイド"), ("/thailand/events/", "タイのイベントカレンダー"), ("/#apps", "アプリ"), ("/#books", "Kindle本"), ("/#photos", "タイの写真"), ("/#about", "TakaTobiとは"),
        ("https://kankoutaishi.hatenablog.com/", "旅ブログ「勝手に観光大使w」"),
        ("https://www.instagram.com/takatobi_thailand/", "Instagram"),
        ("https://www.threads.com/@takatobi_thailand", "Threads")]

# ===== 検索（SEO）用：タイトル・説明文・構造化データ・計測・アプリの案内 =====
def ga_tag():
    if not GA_ID:
        return ""
    return (f'<script async src="https://www.googletagmanager.com/gtag/js?id={GA_ID}"></script>\n'
            f"<script>window.dataLayer=window.dataLayer||[];function gtag(){{dataLayer.push(arguments);}}gtag('js',new Date());gtag('config','{GA_ID}',{{allow_google_signals:false,allow_ad_personalization_signals:false}});</script>\n")

def ld_json(obj):
    """構造化データ（JSON-LD）。</script> で途切れないよう < を逃がす"""
    return '<script type="application/ld+json">' + json.dumps(obj, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c") + "</script>\n"

def ev_years(evs):
    """これから開催のイベントの年（例：【2026-2027年】）"""
    today = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7))).strftime("%Y-%m-%d")
    ys = sorted({max(e["start"], today)[:4] for e in evs if e["start"] and (e["end"] or e["start"]) >= today})
    return "" if not ys else f"【{ys[0]}年】" if len(ys) == 1 else f"【{ys[0]}-{ys[-1]}年】"

def crumbs_ld(crumbs, url):
    return {"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": i + 1, "name": t, "item": (SITE_URL + h) if h else url}
        for i, (h, t) in enumerate(crumbs)]}

def short_pref(p):
    return "バンコク" if p["id"] == "TH-10" else p["name_ja"]

def clip_sentences(text, limit):
    """文の切れ目（。）で limit 文字までに収める。最初の1文は長くても残す"""
    out = ""
    for t in re.findall(r"[^。]*。|[^。]+$", re.sub(r"\s+", "", text or "")):
        if out and len(out) + len(t) > limit:
            break
        out += t
    return out

def prov_seo(p, spots, has_access, has_stay):
    """県ページのタイトルと説明文"""
    n = short_pref(p)
    title = f'{n}の観光ガイド｜観光スポット{len(spots)}選{"・アクセス" if has_access else ""}・気候｜TakaTobi'
    names = "、".join(x["name_ja"] for x in sorted(spots, key=lambda x: x["id"])[:3])
    also = (["アクセス"] if has_access else []) + (["泊まるエリア"] if has_stay else []) + ["月別の気候"]
    return title, (f'{p["title"]}。{names}{"など、" if len(spots) > 3 else "の"}{n}の観光スポット{len(spots)}か所を紹介。{"・".join(also)}もまとめています。')

def spot_seo(x, p):
    """スポットページのタイトルと説明文。ページに実際に載っている項目だけを書く"""
    items = (["行き方"] if x.get("access") else []) + (["料金"] if re.search(r"\d+バーツ|無料", x.get("price") or "") else []) + ["見どころ"]
    if re.search(r"服装|肩|ひざ|羽織", x.get("tips") or ""):
        items.append("服装")
    title = f'{x["name_ja"]}の{"・".join(items)}｜{short_pref(p)}の観光スポット｜TakaTobi'
    also = [w for k, w in (("access", "行き方"), ("price", "料金・時間"), ("duration", "所要時間の目安"), ("tips", "訪問時の注意点")) if x.get(k)]
    tail = f'{"・".join(also)}も紹介。' if also else ""
    head = f'タイ・{short_pref(p)}の{x["name_ja"]}。'
    return title, head + clip_sentences(x["facts"] + x["highlights"], 115 - len(head) - len(tail)) + tail

def map_place_id(ftid):
    """GoogleマップのURLに出る場所の番号（0x…:0x…）を、リンクで使う場所ID（ChIJ…）に直す"""
    a, b = (int(v, 16).to_bytes(8, "little") for v in ftid.split(":"))
    return base64.urlsafe_b64encode(b"\x0a\x12\x09" + a + b"\x11" + b).decode().rstrip("=")

def map_link(x, p):
    """Googleマップの検索リンク。Excelの「地図検索語」があればそれで、無ければタイ語名（無ければ英語名）＋県名で探すので、同じ名前の別の場所に行きにくい。「GoogleマップID」があれば、その場所を直接開く"""
    parts = [re.sub(r"\s*[（(][^）)]*[）)]", "", t).strip() for t in x["name_official"].split(" / ")]
    th = next((t for t in parts if re.search(r"[\u0E00-\u0E7F]", t)), "")
    q = x.get("map_query") or (f'{th} {p["name_th"]}' if th else f'{parts[0] or x["name_ja"]} {p["name_en"]} Thailand')
    return ('<a class="g-btn" href="https://www.google.com/maps/search/?api=1&amp;query=' + urllib.parse.quote(q) +
            ("&amp;query_place_id=" + map_place_id(x["map_ftid"]) if x.get("map_ftid") else "") +
            '" target="_blank" rel="noopener">Googleマップで探す ↗</a>')

def operator_html():
    """各ページの下に出す、運営者の短い紹介"""
    return ('<aside class="g-wrap g-op" aria-label="このサイトの運営者"><img src="/images/small/brand-logo.webp" alt="" width="44" height="44" loading="lazy" decoding="async">'
            '<div><p class="g-op-n">運営：Tak@（TakaTobi）</p>'
            '<p class="g-op-t">タイ在住。タイ国政府観光庁認定 タイランド・スペシャリスト。出典を確認しながらまとめ、実際に訪れた場所には自分で撮った写真や体験も載せています。</p>'
            '<a class="g-op-l" href="/#about">TakaTobiについて ›</a></div></aside>')

def spot_details_html(x):
    """くわしい見どころ：Excelの1行に「見出し｜説明」"""
    rows = [r.split("｜", 1) for r in (x.get("details") or "").split("\n") if "｜" in r]
    if not rows:
        return ""
    li = "".join(f'<div class="g-info"><h3>{E(h.strip())}</h3><p>{E(t.strip())}</p></div>' for h, t in rows)
    return f'\n<section class="g-sec"><h2 class="g-h2">{E(x["name_ja"])}をもっと楽しむ</h2><div class="g-infos">{li}</div></section>'

def spot_visit_html(x):
    """TAKAが実際に行った時の体験と、ブログ記事へのリンク"""
    if not x.get("visit"):
        return ""
    ps = "".join(f"<p>{E(t.strip())}</p>" for t in x["visit"].split("\n") if t.strip())
    link = (f'<a class="g-btn" href="{E(x["blog_url"])}" target="_blank" rel="noopener">写真と体験をブログで読む ↗</a>'
            f'<p class="g-muted g-small g-visit-b">旅ブログ「勝手に観光大使w」：{E(x.get("blog_title"))}</p>') if x.get("blog_url") else ""
    when = f'　/　{E(x["visit_when"])}' if x.get("visit_when") else ""
    return (f'\n<section class="g-sec g-visit"><h2 class="g-h2">実際に行ってみて</h2>'
            f'<p class="g-muted g-small g-visit-w">書いた人：Tak@（TakaTobi）{when}</p>{ps}'
            f'<p class="g-note">訪れた当時の体験です。お店や営業時間は変わっていることがあります。</p>{link}</section>')

def spot_ld(x, p, url, image):
    d = {"@context": "https://schema.org", "@type": "TouristAttraction", "name": x["name_ja"],
         "description": x["facts"], "url": url,
         "address": {"@type": "PostalAddress", "addressRegion": p["name_en"], "addressCountry": "TH"}}
    alt = [a.strip() for a in (x["name_official"] or "").split(" / ") if a.strip()]
    if alt:
        d["alternateName"] = alt
    if image:
        d["image"] = SITE_URL + image
    return d

# 各ページの一番下（フッターの上）に出す、小さな案内。名前と説明はトップページと同じ
PROMO = [("https://yubisashi.takatobi.jp/lp.html", "/images/small/app-yubisashi.webp", 400, 450, "指さしタイ", "画面を見せるだけで伝わる旅行会話帳"),
         ("https://poca.takatobi.jp/lp.html", "/images/small/app-thai-pocket-cards.webp", 400, 498, "Thai Pocket Cards", "単語・会話・文法をカードで覚える学習アプリ"),
         ("https://www.amazon.co.jp/dp/B0HTY36RSB", "/images/small/book-junbicho.webp", 400, 640, "初タイ旅行で困らないための準備帳", "出発前に読んでおきたいKindle本")]

def promo_html():
    li = "".join(f'<a class="g-pr-i" href="{h}"{" target=_blank rel=noopener" if "amazon" in h else ""}>'
                 f'<span class="g-pr-im"><img src="{im}" alt="" width="{w}" height="{ht}" loading="lazy" decoding="async"></span>'
                 f'<span class="g-pr-t"><b>{E(n)}</b><small>{E(t)}</small></span></a>' for h, im, w, ht, n, t in PROMO)
    return f'<aside class="g-wrap g-pr" aria-label="TakaTobiのアプリと本"><p class="g-pr-h">タイ旅行に役立つ、TakaTobiのアプリと本</p><div class="g-pr-l">{li}</div></aside>'

def page(title, desc, body, crumbs, footer_html, path="", image=None, ld=None, root=f"{GUIDE_ROOT}/", extras=True):
    """path：/thailand/ から先のURL（例 "phichit/"）。image：共有時に出す写真（/images/... のパス）。
    root：/thailand/ の外に置くページの時だけ "" にする。extras：運営者の紹介とアプリの案内を出すか"""
    menu = "".join(f'<a href="{h}" class="menu-link">{t}</a>' for h, t in MENU)
    bc = " <span>›</span> ".join(f'<a href="{h}">{E(t)}</a>' if h else f'<span aria-current="page">{E(t)}</span>'
                                for h, t in crumbs)
    robots = '<meta name="robots" content="noindex, nofollow">\n' if NOINDEX else ""
    url = f"{SITE_URL}/{root}{path}"
    og = (f'<link rel="canonical" href="{E(url)}">\n'
          f'<meta property="og:type" content="website">\n<meta property="og:site_name" content="TakaTobi">\n'
          f'<meta property="og:locale" content="ja_JP">\n<meta property="og:title" content="{E(title)}">\n'
          f'<meta property="og:description" content="{E(desc)}">\n<meta property="og:url" content="{E(url)}">\n'
          + (f'<meta property="og:image" content="{E(SITE_URL + image)}">\n<meta name="twitter:card" content="summary_large_image">\n'
             if image else '<meta name="twitter:card" content="summary">\n'))
    return f'''<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
<title>{E(title)}</title>
<meta name="description" content="{E(desc)}">
{robots}{og}{ld_json(crumbs_ld(crumbs, url))}{ld_json(ld) if ld else ""}{ga_tag()}<meta name="theme-color" content="#0E1424">
<link rel="icon" href="/images/favicon-192.png">
<link rel="apple-touch-icon" href="/images/apple-touch-icon.png">
{FONTS}
<link rel="stylesheet" href="/{GUIDE_ROOT}/guide.css?v={CSS_VER}">
</head>
<body>
<div class="g-page">
<header class="g-hdr">
  <a href="/" class="g-logo"><span class="g-logo-c"><img src="/images/small/brand-logo.webp" alt="TakaTobi"></span><span class="g-logo-t">TakaTobi</span></a>
  <div class="g-menu">
    <button type="button" id="menuBtn" aria-label="メニュー" aria-expanded="false" aria-controls="siteMenu"><svg aria-hidden="true" width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><path id="menuIcon" d="M4 7h16M4 12h16M4 17h16"></path></svg></button>
    <nav id="siteMenu" aria-label="メニュー" style="display:none">{menu}</nav>
  </div>
</header>
<nav class="g-bc" aria-label="パンくずリスト">{bc}</nav>
<main>
{body}
</main>
{operator_html() + chr(10) + promo_html() if extras else ""}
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
// 地図：県・地域をタッチ／クリック／Enterで移動する。
// SVGの中を<a>リンクにすると、iPhoneのSafariがタッチ時の暗い枠を地図の左上から大きくずれた形で描くため、リンクにはしない。
document.querySelectorAll('.g-map').forEach(function(m){{
  function go(e){{
    var g=e.target&&e.target.closest?e.target.closest('[data-href]'):null;
    if(!g||!m.contains(g))return;
    var u=g.getAttribute('data-href');
    if(e.metaKey||e.ctrlKey||e.button===1){{window.open(u,'_blank');}}else{{location.href=u;}}
  }}
  m.addEventListener('click',go);
  m.addEventListener('auxclick',function(e){{if(e.button===1)go(e);}});
  m.addEventListener('keydown',function(e){{if(e.key==='Enter'||e.key===' '){{e.preventDefault();go(e);}}}});
}});
document.addEventListener('touchstart',function(){{}},{{passive:true}});
// トップページ：県名ボタンにカーソルを乗せる（またはTabで選ぶ）と、地図のその県を光らせる
document.querySelectorAll('.g-pbtn[data-pid]').forEach(function(b){{
  var pv=document.querySelector('.mp-top .mp-pv[data-pid="'+b.getAttribute('data-pid')+'"]');
  if(!pv)return;
  function on(){{pv.classList.add('is-hl');}}
  function off(){{pv.classList.remove('is-hl');}}
  b.addEventListener('mouseenter',on);b.addEventListener('mouseleave',off);
  b.addEventListener('focus',on);b.addEventListener('blur',off);
}});
</script>
<script>{EVENTS_JS}{EVENTS_PAGE_JS}{PROV_EVENTS_JS}</script>
</body>
</html>
'''

SMALL_DIR = "/images/small/"   # 軽い版の写真（tools/make_small_photos.py が作る）
# 画面での写真の大きさの目安。スマホは画面がきれいなので、必要以上に大きい写真を選ばないよう少し控えめに書く
SIZES_CARD = "(max-width:760px) 40vw, 380px"
SIZES_WIDE = "(max-width:760px) 80vw, 1152px"
SIZES_SUB = "(max-width:760px) 80vw, 560px"
SIZES_EVENT = "(max-width:640px) 80vw, 240px"
SIZES_MINI = "(max-width:760px) 30vw, 200px"

def small_src(p, width):
    """軽い版があればそのURL、無ければ空（まだ作っていない写真は元の写真をそのまま使う）"""
    rel = f'{SMALL_DIR}{os.path.splitext(os.path.basename(p["src"]))[0]}-{width}.webp'
    return rel if os.path.exists(os.path.join(SITE_DIR, rel.strip("/"))) else ""

def img_tag(p, cls, alt, eager=False, sizes=SIZES_CARD):
    if not p:
        return (f'<img src="{FALLBACK_IMAGE}" alt="写真準備中" class="{cls}" width="1200" height="800">')
    wh = f' width="{p["width"]}" height="{p["height"]}"' if p.get("width") else ""
    load = 'fetchpriority="high"' if eager else 'loading="lazy"'
    ss = [f"{u} {w}w" for w in (480, 960, 1280) for u in [small_src(p, w)] if u]
    srcset = f' srcset="{", ".join(ss)}" sizes="{sizes}"' if ss else ""
    return f'<img src="{E(p["src"])}"{srcset} alt="{E(alt)}" class="{cls}"{wh} {load} decoding="async" data-fb>'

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

# ===== 地図（トップページ・地域ページ） ==============================
# 地図データ: tools/map/thailand_map.json（tools/make_map_data.py で Natural Earth から作成。パブリックドメイン）
MAP_JSON = os.path.join(os.path.dirname(os.path.abspath(__file__)), "map", "thailand_map.json")
# 地域ページのURL（/thailand/<slug>/）と英字ラベル。県のslugと重ならない名前にする
REGION_INFO = {"北部": ("north", "NORTH"), "東北部（イサーン）": ("northeast", "NORTHEAST"), "中部": ("central", "CENTRAL"),
               "東部": ("east", "EAST"), "西部": ("west", "WEST"), "南部": ("south", "SOUTH")}
# トップの地図に置く地域名の位置（地図座標）。lead があれば、地域の中の点 lead と線で結ぶ
REGION_LABEL = {"北部": {"at": (150, 190)}, "東北部（イサーン）": {"at": (430, 300)}, "中部": {"at": (290, 650), "lead": (232, 445)},
                "東部": {"at": (345, 520)}, "西部": {"at": (95, 480)}, "南部": {"at": (182, 830)}}
MAP_SCREEN_W = 335   # 地域ページの地図がスマホで表示される幅（px）。県名の文字の大きさの基準
LABEL_PX = 11        # 県名の文字の大きさ（スマホでのpx）
REGION_LABEL_PX = {"東北部（イサーン）": 10, "南部": 10}   # 県が多く名前の長い地域・県の幅が細い南部は、県名を少し小さくする
LABEL_HALO = 0.6     # 県名の縁取りの太さ（文字の大きさに対する比）
MAP_NUMBER_BELOW = 0.25 # 県名が自分の県の中に収まる県がこの割合より少ない地域は、地図に番号を置き下に一覧を出す

def ken(members):
    """地域の県の数につける単位。バンコク都がある地域だけ「都県」、ほかは「県」"""
    return "都県" if any("都" in (p.get("unit") or "") for p in members) else "県"

def map_rings(d):
    return [[tuple(map(float, pt.split(","))) for pt in r.rstrip("Z").split("L")] for r in d.split("M") if r]

def in_rings(x, y, rings):
    inside = False
    for ring in rings:
        n = len(ring)
        for i in range(n):
            x1, y1 = ring[i]; x2, y2 = ring[(i + 1) % n]
            if (y1 > y) != (y2 > y) and x < (x2 - x1) * (y - y1) / (y2 - y1) + x1:
                inside = not inside
    return inside

def text_w(t, fs):
    return sum(fs * (0.6 if ord(c) < 128 else 1.0) for c in t)

LINE_H = 1.1   # 2行にした県名の行の間隔（文字の大きさに対する比）
# 県名を2行に分ける位置（意味の切れ目）。ここに無い県名は2行にしない
MAP_BREAK = {"ナコーンラーチャシーマー": "ナコーン|ラーチャ|シーマー", "ウボンラーチャターニー": "ウボン|ラーチャ|ターニー",
             "アムナートチャルーン": "アムナート|チャルーン", "ノーンブアランプー": "ノーン|ブア|ランプー",
             "ウドーンターニー": "ウドーン|ターニー", "マハーサーラカーム": "マハー|サーラ|カーム", "サコンナコーン": "サコン|ナコーン",
             "ナコーンパノム": "ナコーン|パノム", "ムクダーハーン": "ムクダー|ハーン", "チャイヤプーム": "チャイヤ|プーム",
             "シーサケート": "シー|サケート", "コーンケーン": "コーン|ケーン", "ローイエット": "ローイ|エット",
             "ノーンカーイ": "ノーン|カーイ", "カーラシン": "カーラ|シン", "ヤソートーン": "ヤソー|トーン",
             "ナコーンパトム": "ナコーン|パトム", "ナコーンサワン": "ナコーン|サワン", "ナコーンナーヨック": "ナコーン|ナーヨック",
             "ピッサヌローク": "ピッサヌ|ローク", "サムットプラーカーン": "サムット|プラーカーン", "サムットサーコーン": "サムット|サーコーン",
             "サムットソンクラーム": "サムット|ソンクラーム", "ウッタラディット": "ウッタラ|ディット", "カムペーンペット": "カムペーン|ペット",
             "ペッチャブーン": "ペッチャ|ブーン", "メーホンソーン": "メー|ホンソーン", "ウタイターニー": "ウタイ|ターニー",
             "パトゥムターニー": "パトゥム|ターニー", "ノンタブリー": "ノンタ|ブリー", "プラーチーンブリー": "プラーチーン|ブリー",
             "チャチューンサオ": "チャチューン|サオ", "カンチャナブリー": "カンチャナ|ブリー", "ペッチャブリー": "ペッチャ|ブリー",
             "プラチュアップキーリーカン": "プラチュアップ|キーリーカン", "スパンブリー": "スパン|ブリー", "ラーチャブリー": "ラーチャ|ブリー",
             "チャンタブリー": "チャンタ|ブリー", "チョンブリー": "チョン|ブリー",
             "ナコーンシータンマラート": "ナコーン|シー|タンマラート", "スラートターニー": "スラート|ターニー",
             "ナラーティワート": "ナラー|ティワート", "チュンポーン": "チュン|ポーン", "パッタルン": "パッタ|ルン",
             "パッタニー": "パッタ|ニー", "ソンクラー": "ソン|クラー"}

def label_lines(name):
    """県名の並べ方の候補：1行、2行（5文字以上の時）"""
    out = [[name]]
    parts = MAP_BREAK.get(name, name).split("|")
    n = len(parts)
    # 切れ目の位置の組み合わせで、2行・3行の並べ方を作る（各行は切れ目でだけ分ける）
    for k in (2, 3):
        if n < k:
            continue
        for cut in itertools.combinations(range(1, n), k - 1):
            b = (0,) + cut + (n,)
            out.append(["".join(parts[b[i]:b[i + 1]]) for i in range(k)])
    return out

def place_labels(items, vb, fs):
    """県名を重ならないように置く。1行で自分の県の中に収まらない長い県名は2行にする。
    置けない時は近くの空いた場所へずらす。ずらした先が自分の県の外で、県の点にもかかっていない時だけ、
    県の中の点と線で結ぶ。
    items: [{"name","rep","rings","area"}] → 各itemに x, y, box, lead(bool), lines を足して返す"""
    vx, vy, vw, vh = vb
    gap = fs * 0.18
    placed = []
    def ok(b, me):
        x, y, w, h = b
        if x < vx + gap or y < vy + gap or x + w > vx + vw - gap or y + h > vy + vh - gap:
            return False
        for o in placed:
            ox, oy, ow, oh = o["box"]
            if x < ox + ow + gap and ox < x + w + gap and y < oy + oh + gap and oy < y + h + gap:
                return False
            if o["lead"]:  # 他の県の点や線の起点にかぶせない
                px, py = o["rep"]
                if x - gap < px < x + w + gap and y - gap < py < y + h + gap:
                    return False
        for o in items:  # まだ置いていない県の中心をふさがない
            if o is not me and "box" not in o:
                px, py = o["rep"]
                if x < px < x + w and y < py < y + h:
                    return False
        return True
    cands = [(0, 0)] + [(fs * k * math.cos(math.radians(a)), fs * k * math.sin(math.radians(a)) * 0.8)
                        for k in (0.7, 1.2, 1.8, 2.5, 3.3, 4.2, 5.2, 6.5, 8, 10) for a in range(0, 360, 20)]
    def inside_rate(it, b, lines):
        """県名の文字の部分のうち、自分の県の中にある割合（行ごとに横5点×縦2点を調べる）"""
        x, y, w, h = b
        cy = y + h / 2
        pts = [(x + w * (i + .5) / 5, cy + fs * LINE_H * (k - (len(lines) - 1) / 2) + e)
               for k in range(len(lines)) for e in (-fs * 0.3, fs * 0.3) for i in range(5)]
        return sum(in_rings(px, py, it["rings"]) for px, py in pts) / len(pts)
    def search(it, lines):
        """この並べ方での (中に収まる位置, 線なしで分かる位置, 線で結ぶ位置)"""
        w = max(text_w(t, fs) for t in lines)
        h = fs * (1.15 + LINE_H * (len(lines) - 1))
        rx, ry = it["rep"]
        plain = leader = None
        for dx, dy in cands:
            cx, cy = rx + dx, ry + dy
            b = (cx - w / 2, cy - h / 2, w, h)
            if not ok(b, it):
                continue
            # 各行の上下の端の左・中央・右が自分の県の中に収まるか（候補は県の点に近い順なので、最初に見つかった所を使う）
            rows = [cy + fs * LINE_H * (k - (len(lines) - 1) / 2) + e for k in range(len(lines)) for e in (-fs * 0.4, fs * 0.4)]
            inside = all(in_rings(px, ry_, it["rings"]) for ry_ in rows for px in (b[0], cx, b[0] + w))
            if inside:
                return (cx, cy, b, False), plain, leader
            # 県名の中心が自分の県の中にある、または県名が県の点の上にかかっている時は、
            # どの県の名前か見て分かるので、ピンと線は付けない。その中では、県の中に入る部分が多く、点に近い所を選ぶ
            covers = b[0] <= rx <= b[0] + w and b[1] <= ry <= b[1] + h
            if covers or in_rings(cx, cy, it["rings"]):
                sc = inside_rate(it, b, lines) - math.hypot(dx, dy) / fs * 0.02
                if plain is None or sc > plain[0]:
                    plain = (sc, (cx, cy, b, False))
            if leader is None:
                leader = (cx, cy, b, True)
        return None, plain, leader
    def put(it, lines, r, kind):
        it["lines"], it["fit"] = lines, kind
        it["x"], it["y"], it["box"], it["lead"] = r
        placed.append(it)
    # 1回目：自分の県の中に収まる県名を、小さい県から先に置く（はみ出す県名に場所を取られないように）
    for it in sorted(items, key=lambda i: i["area"]):
        for lines in label_lines(it["name"]):
            r = search(it, lines)[0]
            if r is not None:
                put(it, lines, r, 0); break
    # 2回目：収まらなかった県名を、空いた場所に置く（線なしで分かる位置 → 線で結ぶ位置）
    for it in sorted((i for i in items if "box" not in i), key=lambda i: i["area"]):
        res = [(lines, search(it, lines)) for lines in label_lines(it["name"])]
        best = None
        for lines, r in res:
            if r[0] is not None:
                best = (lines, r[0], 0); break
        if best is None:   # 線なしで分かる位置：県の中に入る部分がいちばん多い並べ方（同じなら行の少ない方）
            pl = [(r[1][0] - len(lines) * 0.03, lines, r[1][1]) for lines, r in res if r[1] is not None]
            if pl:
                sc, lines, pos = max(pl, key=lambda t: t[0])
                best = (lines, pos, 1)
        if best is None:
            for lines, r in res:
                if r[2] is not None:
                    best = (lines, r[2], 2); break
        if best is None:  # どうしても置けない時は中心に置く
            rx, ry = it["rep"]; w, h = text_w(it["name"], fs), fs * 1.15
            best = ([it["name"]], (rx, ry, (rx - w / 2, ry - h / 2, w, h), False), 9)
        put(it, *best)
    return items

def leader_end(it):
    """線の終点：文字の枠の、県の点に近い辺の中点"""
    x, y, w, h = it["box"]; px, py = it["rep"]
    cx, cy = x + w / 2, y + h / 2
    if abs(px - cx) / (w / 2 + 1e-6) > abs(py - cy) / (h / 2 + 1e-6):
        return (x if px < cx else x + w, cy)
    return (cx, y if py < cy else y + h)

def svg_top_map(M, provs, region_pages):
    """トップページの地図：6地域。県ページのある地域は地域ページへのリンク"""
    s = []
    for pid, g in M["provinces"].items():
        on = provs[pid]["region"] in region_pages
        s.append(f'<path class="mp-pv{" is-on" if on else ""}" data-pid="{pid}" d="{g["d_lo"]}"/>')
    order = [r for r in REGION_INFO if r in M["regions"]]
    for r in order:
        g = M["regions"][r]; on = r in region_pages
        s.append(f'<path class="mp-rg{" is-on" if on else ""}" d="{g["d"]}"/>')
    for r in order:
        g = M["regions"][r]; L = REGION_LABEL[r]; x, y = L["at"]; on = r in region_pages
        n = sum(1 for p in provs.values() if p["region"] == r)
        pub = sum(1 for p in provs.values() if p["region"] == r and p["has_page"])
        u = ken([p for p in provs.values() if p["region"] == r])
        sub = (f"{n}{u}" if pub == n else f"{pub}/{n}{u}") if on else "準備中"
        name = r.replace("（イサーン）", "")
        lab = ""
        if "lead" in L:
            lx, ly = L["lead"]
            lab += f'<path class="mp-ld" d="M{lx},{ly}L{x},{y - 36}"/><circle class="mp-dot" cx="{lx}" cy="{ly}" r="4"/>'
        lab += (f'<text class="mp-rt" x="{x}" y="{y}">{E(name)}</text>'
                f'<text class="mp-rs" x="{x}" y="{y + 36}">{sub}</text>')
        if on:
            slug = REGION_INFO[r][0]
            s.append(f'<g class="mp-ln" data-href="/{GUIDE_ROOT}/{slug}/" role="link" tabindex="0" aria-label="{E(r)}の{u}を見る"><path class="mp-hit" d="{g["d"]}"/>{lab}</g>')
        else:
            s.append(f'<g class="mp-off">{lab}</g>')
    return (f'<svg class="mp mp-top" viewBox="0 0 {M["vw"]} {M["vh"]}" role="img" aria-label="タイの地域地図">'
            + "".join(s) + "</svg>")

def svg_region_map(M, provs, region):
    """地域ページの地図：地域を拡大し、県ごとにリンク。県名は重ならないように配置"""
    x0, y0, x1, y1 = M["regions"][region]["bbox"]
    vw0 = x1 - x0
    lpx = REGION_LABEL_PX.get(region, LABEL_PX)
    fs = lpx * (vw0 * 1.2) / MAP_SCREEN_W
    pad = max(fs * 2.5, vw0 * 0.08)
    vb = (x0 - pad, y0 - pad, x1 - x0 + 2 * pad, y1 - y0 + 2 * pad)
    fs = lpx * vb[2] / MAP_SCREEN_W
    s = []
    for pid, g in M["provinces"].items():   # 周りの県（薄く）
        if provs[pid]["region"] == region:
            continue
        bx0, by0, bx1, by1 = g["bbox"]
        if bx1 < vb[0] or by1 < vb[1] or bx0 > vb[0] + vb[2] or by0 > vb[1] + vb[3]:
            continue
        s.append(f'<path class="mp-nb" d="{g["d"]}"/>')
    items = []
    for pid in M["regions"][region]["ids"]:
        g = M["provinces"][pid]; p = provs[pid]
        items.append({"id": pid, "p": p, "name": p["name_ja"], "rep": tuple(g["rep"]), "area": g["area"],
                      "rings": map_rings(g["d"]), "d": g["d"]})
    place_labels(items, vb, fs)
    # 県名が自分の県の中に半分も収まらない地域（県が多く名前が長い東北部など）は、地図には番号を置き、
    # 地図の下に「番号・県名」の一覧を出す（はみ出した県名ではどの県か分からないため）
    numbered = sum(1 for it in items if it["fit"] == 0) < len(items) * MAP_NUMBER_BELOW
    order = {p["id"]: k for k, p in enumerate(p for p in provs.values() if p["region"] == region)}
    for it in items:
        it["no"] = order[it["id"]] + 1
    for it in items:
        p = it["p"]
        shape_ = f'<path class="mp-pv{" is-on" if p["has_page"] else ""}" d="{it["d"]}"/>'
        if numbered:
            px, py = it["rep"]; r_ = fs * 0.78
            it["box"] = (px - r_, py - r_, 2 * r_, 2 * r_)
            lab = (f'<circle class="mp-nc" cx="{px:.1f}" cy="{py:.1f}" r="{r_:.2f}" style="stroke-width:{fs * 0.12:.2f}px"/>'
                   f'<text class="mp-nt" x="{px:.1f}" y="{py + fs * 0.32:.1f}" font-size="{fs * 0.88:.2f}" aria-label="{E(p["name_ja"])}">{it["no"]}</text>')
            it["svg_shape"], it["svg_lab"] = shape_, lab
            continue
        lab = ""
        if it["lead"]:
            ex, ey = leader_end(it); px, py = it["rep"]
            lab += (f'<path class="mp-ld" d="M{px:.1f},{py:.1f}L{ex:.1f},{ey:.1f}"/>'
                    f'<circle class="mp-dot" cx="{px:.1f}" cy="{py:.1f}" r="{fs * 0.22:.2f}"/>')
        # 縁取りの太さは文字の大きさに比例させる（地域によって地図の縮尺が違っても見た目をそろえる）
        n = len(it["lines"])
        y1 = it["y"] + fs * 0.38 - fs * LINE_H * (n - 1) / 2
        if n == 1:
            body = E(p["name_ja"])
        else:
            body = "".join(f'<tspan x="{it["x"]:.1f}" y="{y1 + fs * LINE_H * k:.1f}">{E(t)}</tspan>' for k, t in enumerate(it["lines"]))
        lab += (f'<text class="mp-lb" x="{it["x"]:.1f}" y="{y1:.1f}" font-size="{fs:.2f}" '
                f'style="stroke-width:{fs * LABEL_HALO:.2f}px" aria-label="{E(p["name_ja"])}">{body}</text>')
        it["svg_shape"], it["svg_lab"] = shape_, lab
    # 県の形 → 線・点 → 県名 の順に重ねる（県名がいちばん上）
    for it in items:
        p = it["p"]
        if p["has_page"]:
            s.append(f'<g class="mp-ln" data-href="/{GUIDE_ROOT}/{p["slug"]}/" role="link" tabindex="0" aria-label="{E(p["name_ja"])}">{it["svg_shape"]}</g>')
        else:
            s.append(f'<g class="mp-off">{it["svg_shape"]}</g>')
    for it in items:
        p = it["p"]
        bx, by, bw, bh = it["box"]
        hit = f'<rect class="mp-hit" x="{bx:.1f}" y="{by:.1f}" width="{bw:.1f}" height="{bh:.1f}"/>'
        if p["has_page"]:
            s.append(f'<g class="mp-ln" data-href="/{GUIDE_ROOT}/{p["slug"]}/" aria-hidden="true">{hit}{it["svg_lab"]}</g>')
        else:
            s.append(f'<g class="mp-off">{it["svg_lab"]}</g>')
    svg = (f'<svg class="mp mp-reg" viewBox="{vb[0]:.1f} {vb[1]:.1f} {vb[2]:.1f} {vb[3]:.1f}" role="img" aria-label="{E(region)}の地図">'
           + "".join(s) + "</svg>")
    leg = ""
    if numbered:
        lis = []
        for it in sorted(items, key=lambda i: i["no"]):
            p = it["p"]
            nm = "<wbr>".join(E(t) for t in label_lines(p["name_ja"])[-1])   # 折り返すなら意味の切れ目で
            inner = f'<span class="mp-leg-n">{it["no"]}</span><span class="mp-leg-t">{nm}</span>'
            lis.append(f'<li><a href="/{GUIDE_ROOT}/{p["slug"]}/">{inner}</a></li>' if p["has_page"]
                       else f'<li class="is-off"><span>{inner}</span></li>')
        leg = f'<ol class="mp-leg" aria-label="地図の番号と県名">{"".join(lis)}</ol>'
    return svg, leg

# ===== 気候（月別の平均気温・降水量） ==============================
# データは tools/make_climate_data.py で作る（WMO気候平年値 1991〜2020年＝タイ気象局の公式値）
CLIMATE_JSON = os.path.join(os.path.dirname(os.path.abspath(__file__)), "climate", "thailand_climate_normals.json")
# 面積・人口のデータは tools/make_stats_data.py で作る（タイ国家統計局の統計年鑑2026・国土地理院の面積調）
STATS_JSON = os.path.join(os.path.dirname(os.path.abspath(__file__)), "stats", "thailand_province_stats.json")


def stats_html(p, ST):
    """県ページの「基本データ」：面積・人口・人口密度（全77都県中の順位、日本との広さ比べ）。"""
    d = ST["provinces"].get(p["id"])
    if not d:
        raise SystemExit(f"{p['id']}（{p['name_ja']}）の面積・人口データがありません。tools/make_stats_data.py を確認してください")
    n, src = ST["count"], ST["sources"]
    man = d["population"] / 10000
    tiles = [
        ("面積", f'{d["area_km2"]:,.0f}<small>km²</small>', f'{n}都県中{d["area_rank"]}位<br>{E(d["jp"]["text"])}'),
        ("人口", f'{man:,.1f}<small>万人</small>', f'{d["population"]:,}人・{n}都県中{d["population_rank"]}位<br>{E(d["jp_population"]["text"])}'),
        ("人口密度", f'{d["density"]:,.0f}<small>人/km²</small>', f'{n}都県中{d["density_rank"]}位'),
    ]
    cells = "".join(f'<div class="g-stat"><p class="g-stat-k">{k}</p><p class="g-stat-v">{v}</p><p class="g-stat-s">{s}</p></div>' for k, v, s in tiles)
    a, pp, jp, jpp = src["area"], src["population"], src["japan"], src["japan_population"]
    return (f'<section class="g-sec"><h2 class="g-h2">基本データ</h2><div class="g-stats">{cells}</div>'
            f'<p class="g-stat-src">面積：{E(a["as_of"])}／人口：{E(pp["as_of"])}。出典：<a href="{E(a["url"])}" target="_blank" rel="noopener">{E(a["publisher"])}「Statistical Yearbook Thailand 2026」</a>（表1.23・表1.5）。'
            f'人口密度は人口÷面積。日本の面積は<a href="{E(jp["url"])}" target="_blank" rel="noopener">{E(jp["publisher"])}「{E(jp["title"])}」</a>（{E(jp["as_of"])}）、'
            f'日本の人口は<a href="{E(jpp["url"])}" target="_blank" rel="noopener">{E(jpp["publisher"])}「{E(jpp["title"])}」</a>（{E(jpp["as_of"])}）。</p></section>')
# 「おすすめ時期」のうち、どの県にも同じことを書いている定型文。気候グラフで置き換えるため表示しない
GENERIC_SEASON = re.compile(r"^訪問時期は目的地.*出発前に最新の天候・施設情報を確認してください。$")
DRY_MM = 60          # 月の降水量がこれ未満なら「雨が少ない月」（熱帯の乾季の目安とされる値）
NEAR_KM = 15         # 県都から観測所までがこれを超えたら距離を表示する

def month_ranges(ms):
    """[11,12,1,2] → 「11〜2月」。年をまたぐ連続もまとめる"""
    s = set(ms)
    if not s:
        return ""
    if len(s) == 12:
        return "1〜12月"
    out = []
    for a in sorted(m for m in s if (m - 2) % 12 + 1 not in s):
        b = a
        while b % 12 + 1 in s:
            b = b % 12 + 1
        out.append(f"{a}月" if a == b else f"{a}〜{b}月")
    return "・".join(out)

def svg_climate(rain, temp, place):
    W, H, L, R, T, B = 340, 198, 34, 30, 18, 18
    pw, ph = W - L - R, H - T - B
    top = max(rain)
    step = 100 if top <= 400 else (200 if top <= 1000 else 300)
    rmax = max(400, math.ceil(top / step) * step)
    tlo, thi = min(15, math.floor(min(temp) / 5) * 5), max(35, math.ceil(max(temp) / 5) * 5)
    bw = pw / 12
    ty = lambda t: T + ph - ph * (t - tlo) / (thi - tlo)
    s = [f'<svg class="g-clim-svg" viewBox="0 0 {W} {H}" role="img" aria-label="{E(place)}の月別の降水量（棒）と平均気温（線）">']
    for v in range(0, rmax + 1, step):
        y = T + ph - ph * v / rmax
        s.append(f'<line class="cg" x1="{L}" x2="{W - R}" y1="{y:.1f}" y2="{y:.1f}"/><text class="cx ce" x="{L - 4}" y="{y + 3:.1f}">{v}</text>')
    for v in range(tlo, thi + 1, 5):
        s.append(f'<text class="cx cs" x="{W - R + 4}" y="{ty(v) + 3:.1f}">{v}</text>')
    for i, r in enumerate(rain):
        h = ph * r / rmax
        s.append(f'<g><title>{i + 1}月：降水量 {r:g}mm・平均気温 {temp[i]:g}℃</title>'
                 f'<rect class="ch" x="{L + bw * i:.1f}" y="{T}" width="{bw:.1f}" height="{ph}"/>'
                 f'<rect class="cb" x="{L + bw * i + bw * .2:.1f}" y="{T + ph - h:.1f}" width="{bw * .6:.1f}" height="{h:.1f}" rx="1.5"/></g>')
        s.append(f'<text class="cx cm" x="{L + bw * i + bw / 2:.1f}" y="{H - 4}">{i + 1}月</text>' if i == 0 else f'<text class="cx cm" x="{L + bw * i + bw / 2:.1f}" y="{H - 4}">{i + 1}</text>')
    pts = " ".join(f"{L + bw * i + bw / 2:.1f},{ty(t):.1f}" for i, t in enumerate(temp))
    s.append(f'<polyline class="cl" points="{pts}"/>')
    s += [f'<circle class="cd" cx="{L + bw * i + bw / 2:.1f}" cy="{ty(t):.1f}" r="2.4"/>' for i, t in enumerate(temp)]
    s.append(f'<text class="cx ce" x="{L - 4}" y="{T - 7}">mm</text><text class="cx cs" x="{W - R + 4}" y="{T - 7}">℃</text>'
             '</svg>')
    return "".join(s), rmax > 400

def climate_html(p, C, PV):
    link = C["provinces"].get(p["id"])
    if not link or link["station"] not in C["stations"]:
        raise SystemExit(f"{p['id']}（{p['name_ja']}）の気候データがありません。tools/make_climate_data.py を確認してください")
    st = C["stations"][link["station"]]
    rain, temp = st["rain_mm"], st["temp_c"]
    svg, wide = svg_climate(rain, temp, p["name_ja"])
    if st["province_id"] == p["id"]:
        where = f'{E(st["name_ja"])}観測所' + (f'（県内・県都から約{round(link["distance_km"] / 5) * 5}km）' if link["distance_km"] > NEAR_KM else "")
    else:
        sp = PV[st["province_id"]]["name_ja"]
        where = f'{E(st["name_ja"])}観測所（{E(sp)}{"" if sp.endswith("都") else "県"}・{E(p["name_ja"])}の県都から約{max(5, round(link["distance_km"] / 5) * 5)}km）'
    dry = month_ranges([i + 1 for i, r in enumerate(rain) if r < DRY_MM])
    wet = sorted(sorted(range(12), key=lambda i: -rain[i])[:2])
    hot, cool = max(range(12), key=lambda i: temp[i]), min(range(12), key=lambda i: temp[i])
    rows = [("雨が少ない時期", f'{dry}<span class="g-muted">（月{DRY_MM}mm未満）</span>' if dry else f'なし<span class="g-muted">（毎月{DRY_MM}mm以上）</span>'),
            ("雨が多い月", "・".join(f'{i + 1}月<span class="g-muted">（{rain[i]:,.0f}mm）</span>' for i in wet)),
            ("最も暑い月", f'{hot + 1}月<span class="g-muted">（平均{temp[hot]:.1f}℃）</span>'),
            ("最も涼しい月", f'{cool + 1}月<span class="g-muted">（平均{temp[cool]:.1f}℃）</span>'),
            ("年間降水量", f'約{sum(rain):,.0f}mm')]
    summ = "".join(f'<li><b>{h}</b><span>{v}</span></li>' for h, v in rows)
    season = p["season"] if p["season"] and not GENERIC_SEASON.match(p["season"]) else ""
    tbl = "".join(f'<tr><th>{i + 1}月</th><td>{temp[i]:.1f}℃</td><td>{rain[i]:,.1f}mm</td></tr>' for i in range(12))
    return (f'<section class="g-sec"><h2 class="g-h2">気候（月別の平均）</h2><div class="g-clim">'
            f'<div class="g-clim-c"><div class="g-clim-lg"><span><i class="g-clim-kb"></i>降水量（mm・棒）</span><span><i class="g-clim-kl"></i>平均気温（℃・線）</span></div>{svg}'
            + ('<p class="g-clim-w">雨の多い地域のため、降水量の目盛りを広げています。</p>' if wide else "")
            + f'</div><div class="g-clim-t"><ul class="g-clim-s">{summ}</ul>'
            + (f'<div class="g-clim-p"><h3>季節・訪問時のポイント</h3><p>{nl(season)}</p></div>' if season else "")
            + f'<details class="g-clim-d"><summary>月別の数値を見る</summary><table><tr><th>月</th><th>平均気温</th><th>降水量</th></tr>{tbl}</table></details>'
            f'<p class="g-clim-src">観測地点：{where}<br>1991〜2020年の平年値（<a href="https://www.tmd.go.th/" target="_blank" rel="noopener">タイ気象局</a>が世界気象機関（WMO）に提出した公式値）。年によって大きく変わるため、目安としてご覧ください。</p>'
            f'</div></div></section>')

# ===== イベント・予約リンク ==========================================
# 13_イベント：1行1イベント。終わったイベントは、見る人の日付（タイ時間）に合わせてJSで隠す（作り直し不要）
# 14_予約リンク：県ごとのホテル・ツアー・移動の予約先（アフィリエイト）。表示＝「表示」の行だけ使う
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
WD = "月火水木金土日"
KIND_ORDER = {"ホテル": 0, "ツアー": 1, "移動": 2}

def build_events(T, provinces, sources, spot_ids, warnings):
    PVID = {p["id"]: p for p in provinces}
    booking, seen = [], set()
    for r in T["booking"]:
        if r.get("表示") != "表示" or not r.get("URL", "").startswith("http"):
            continue
        pid = r.get("県ID（空欄は全国）", "")
        if pid and pid not in PVID:
            warnings.append(f"予約リンク: 県ID {pid} が77県マスターにありません"); continue
        key = (pid, r["サービス"], r["表示名"])
        if key in seen:      # 同じ県・同じサービス・同じ名前は1つだけ
            continue
        seen.add(key)
        booking.append({"province_id": pid, "kind": r["種別"], "service": r["サービス"], "name": r["表示名"],
                        "url": r["URL"], "ad": r.get("広告（アフィリエイト）") == "はい"})
    events = []
    for r in T["events"]:
        if r.get("公開") != "公開":
            continue
        eid = r["イベントID"]
        st, en = r["開始日"][:10], (r["終了日"] or r["開始日"])[:10]
        if not (DATE_RE.match(st) and DATE_RE.match(en)) or en < st:
            warnings.append(f"非公開: {eid}（開始日・終了日を YYYY-MM-DD で、終了日≧開始日に）"); continue
        pv = r["県ID（全国は「全国」）"]
        pids = [] if pv in ("", "全国") else split_ids(pv)
        bad = [x for x in pids if x not in PVID]
        if bad:
            warnings.append(f"非公開: {eid}（県ID {bad} が77県マスターにありません）"); continue
        srcs = split_ids(r["情報源ID"])
        for x in srcs:
            if x not in sources:
                warnings.append(f"{eid}: 情報源ID {x} が07_情報源台帳にありません")
        sps = [x for x in split_ids(r["関連スポットID"]) if x in spot_ids]
        events.append({
            "id": eid, "name_ja": r["イベント名（日本語）"], "name_official": r["正式名称（英語/タイ語）"],
            "province_ids": pids, "place": r["開催地（表示）"], "venue": r["会場"], "start": st, "end": en,
            "date_label": r["日程の表示（任意）"], "certainty": r["日程の確度"] or "確定", "type": r["種別"],
            "summary": r["概要（確認事実）"], "tips": r["旅のヒント（編集）"], "spot_ids": sps,
            "official_url": r["公式URL"] if r["公式URL"].startswith("http") else "",
            "source_ids": srcs, "checked": r["確認日"],
        })
    events.sort(key=lambda e: (e["start"], e["end"], e["id"]))
    return booking, events

def jdate(d, year=True):
    t = datetime.date.fromisoformat(d)
    return (f"{t.year}年" if year else "") + f"{t.month}月{t.day}日（{WD[t.weekday()]}）"

def date_range(e):
    a, b = datetime.date.fromisoformat(e["start"]), datetime.date.fromisoformat(e["end"])
    if a == b:
        return jdate(e["start"])
    if a.year != b.year:
        return f'{jdate(e["start"])}〜{jdate(e["end"])}'
    if a.month != b.month:
        return f'{jdate(e["start"])}〜{jdate(e["end"], year=False)}'
    return f'{jdate(e["start"])}〜{b.day}日（{WD[b.weekday()]}）'

def ev_when(e):
    """見出しの日付。日程未発表（例年）は「1月第3週末（例年）」のような表示を優先"""
    if e["certainty"] == "例年" and e["date_label"]:
        return E(e["date_label"])
    w = E(date_range(e))
    if e["date_label"]:
        w += f'<small>{E(e["date_label"])}</small>'
    return w

def cert_note(e):
    if e["certainty"] == "例年":
        return '<span class="ev-cert">日程未発表・例年の時期</span>'
    if e["certainty"] != "確定":
        return f'<span class="ev-cert">{E(e["certainty"])}</span>'
    return ""

def book_buttons(rows, cls="g-bk"):
    """予約ボタン。広告（アフィリエイト）には rel=sponsored"""
    out = []
    for b in rows:
        rel = "sponsored noopener" if b["ad"] else "noopener"
        out.append(f'<a class="{cls} {cls}-{slugify(b["service"])}" href="{E(b["url"])}" target="_blank" rel="{rel}">'
                   f'<b>{E(b["service"])}</b><span>{E(b["name"])}</span></a>')
    return "".join(out)

# 広告の表示は見出し横の「広告を含みます」・カードの「広告」ラベルで行う（長い説明文は予約をためらわせるので出さない）
AD_NOTE = ""

def interleave(rows):
    """サービスが偏らないよう、サービスごとに1件ずつ交互に並べる（Klook→GetYourGuide→Klook…）"""
    by = {}
    for b in rows:
        by.setdefault(b["service"], []).append(b)
    out, qs = [], list(by.values())
    while any(qs):
        for q in qs:
            if q: out.append(q.pop(0))
    return out

def official_link(x):
    """05_アクセスの予約URL（公式サイト。広告ではない）をボタン用に"""
    book = any(h in x["url"] for h in ("dticket.railway.co.th", "transport.co.th", "busticket.in.th"))
    return {"service": x["name"], "name": "予約・時刻を調べる" if book else "公式サイトを見る", "url": x["url"], "ad": False}

def bk_block(rows, label, wide=False, one=False, limit=6):
    """予約ボタンのまとまり。広告を含む時はラベルの横に「広告」。limit件より多い分は折りたたむ"""
    if not rows:
        return ""
    ad = '<span class="g-adlbl">広告</span>' if any(b["ad"] for b in rows) else ""
    cls = "g-bks g-bks-1" if one else "g-bks"
    first, rest = rows[:limit], rows[limit:]
    more = (f'<details class="g-bkmore"><summary>ほかに{len(rest)}件</summary><div class="{cls}">{book_buttons(rest)}</div></details>'
            if rest else "")
    head = f'<p class="g-bkh">{label}{ad}</p>' if (label or ad) else ""
    return f'<div class="g-bkw{" g-bkw-wide" if wide else ""}">{head}<div class="{cls}">{book_buttons(first)}</div>{more}</div>'

def booking_html(p, booking):
    """県ページの「ホテル・ツアー・移動の予約」"""
    mine = [b for b in booking if b["province_id"] == p["id"]]
    if not mine:
        return ""
    hotels = [b for b in mine if b["kind"] == "ホテル"]
    tours = interleave([b for b in mine if b["kind"] == "ツアー"])
    moves = [b for b in mine if b["kind"] == "移動"] + [b for b in booking if not b["province_id"] and b["kind"] == "移動"]
    parts = []
    if hotels:
        parts.append(f'<div class="g-bkg"><h3>ホテルを探す</h3><div class="g-bks">{book_buttons(hotels)}</div></div>')
    if tours:
        first, rest = tours[:6], tours[6:]
        more = (f'<details class="g-bkmore"><summary>ほかのツアー・体験（{len(rest)}件）</summary><div class="g-bks g-bks-1">{book_buttons(rest)}</div></details>'
                if rest else "")
        parts.append(f'<div class="g-bkg"><h3>ツアー・体験</h3><div class="g-bks g-bks-1">{book_buttons(first)}</div>{more}</div>')
    if moves:
        first, rest = moves[:6], moves[6:]
        more = (f'<details class="g-bkmore"><summary>ほかの行き先・予約先（{len(rest)}件）</summary><div class="g-bks">{book_buttons(rest)}</div></details>'
                if rest else "")
        parts.append(f'<div class="g-bkg"><h3>移動（バス・列車・フェリー）</h3><div class="g-bks">{book_buttons(first)}</div>{more}</div>')
    return (f'<section class="g-sec" id="booking"><h2 class="g-h2">ホテル・ツアー・移動の予約<span class="g-adlbl">広告を含みます</span></h2>'
            + "".join(parts) + AD_NOTE + '</section>')

def ev_card(e, PV, booking, S, events_url, P=None):
    regions = sorted({PV[x]["region"] for x in e["province_ids"]})
    guides = []
    for x in e["province_ids"]:
        p = PV[x]
        if p["has_page"]:
            guides.append(f'<a class="ev-guide" href="/{GUIDE_ROOT}/{p["slug"]}/">{E(p["name_ja"])}の観光ガイド ›</a>')
        else:
            guides.append(f'<span class="ev-guide is-off">{E(p["name_ja"])}の観光ガイド（準備中）</span>')
    off = f'<a class="ev-off-l" href="{E(e["official_url"])}" target="_blank" rel="noopener">公式・詳しい情報 ↗</a>' if e["official_url"] else ""
    bk = []
    for x in e["province_ids"]:
        mine = [b for b in booking if b["province_id"] == x]
        hotels = [b for b in mine if b["kind"] == "ホテル"][:4]
        # バンコクの12Goは「バンコク発」の路線なので、バンコクのイベントには12Goのトップ（タイ国内の移動を探す）だけを出す
        moves = [b for b in mine if b["kind"] == "移動"]
        moves = [b for b in moves if "タイ国内" in b["name"]][:1] if x == "TH-10" else moves[:2]
        if not moves:   # この県行きの12Goが無い時は、12Goのトップ（全国の行）を出す
            moves = [b for b in booking if not b["province_id"] and b["ad"] and b["kind"] == "移動"][:1]
        tours = interleave([b for b in mine if b["kind"] == "ツアー"])
        if not (hotels or moves or tours):
            continue
        p = PV[x]
        tour_link = ""
        if tours:
            if p["has_page"]:
                tour_link = f'<a class="ev-tours" href="/{GUIDE_ROOT}/{p["slug"]}/#tours">{E(p["name_ja"])}のツアー・体験（{len(tours)}件）›</a>'
            else:
                hotels = hotels + tours[:2]
        bk.append(f'<div class="ev-bk"><p class="ev-bk-h">{E(p["name_ja"])}の宿・ツアー・移動<span class="g-adlbl">広告</span></p>'
                  f'<div class="g-bks">{book_buttons(hotels + moves)}</div>{tour_link}</div>')
    if not e["province_ids"]:   # 全国のイベント：全国向けの予約リンク（広告のもの）
        nat = [b for b in booking if not b["province_id"] and b["ad"]]
        if nat:
            bk.append(f'<div class="ev-bk"><p class="ev-bk-h">タイ国内の移動<span class="g-adlbl">広告</span></p><div class="g-bks">{book_buttons(nat)}</div></div>')
    srcs = ", ".join(f'<a href="{E(S[i]["url"])}" target="_blank" rel="noopener">{E(S[i]["publisher"])}</a>' for i in e["source_ids"] if i in S and S[i]["url"])
    venue = "・".join(v for v in (e["place"], e["venue"]) if v)
    return f'''<article class="ev-card" id="{e["id"].lower()}" data-start="{e["start"]}" data-end="{e["end"]}" data-est="{1 if e["certainty"] == "例年" else 0}" data-pids="{" ".join(e["province_ids"])}" data-regions="{E(" ".join(r.replace("（イサーン）", "") for r in regions) or "全国")}">
{ev_photo(P.get(e.get("photo_id")) if P else None, e["name_ja"])}<div class="ev-head">
<p class="ev-date"><span class="ev-when">{ev_when(e)}</span><span class="ev-badge" hidden></span>{cert_note(e)}</p>
<h3 class="ev-name">{E(e["name_ja"])}</h3>
<p class="ev-offn">{E(e["name_official"])}</p>
<p class="ev-place"><span class="g-tag">{E(e["type"])}</span>{E(venue)}</p></div>
<p class="ev-sum">{nl(e["summary"])}</p>
{f'<p class="ev-tip"><b>旅のヒント</b>{nl(e["tips"])}</p>' if e["tips"] else ""}
<div class="ev-links">{"".join(guides)}{off}</div>
{"".join(bk)}
{f'<p class="ev-src">情報源：{srcs}（{E(e["checked"])}確認）</p>' if srcs else ""}
</article>'''

def ev_photo(p, alt):
    """イベントカードの写真（右上。スマホでは上）とクレジット"""
    if not p:
        return ""
    src = "" if p.get("own") else f' <a href="{E(p["source_page_url"])}" target="_blank" rel="noopener">原典</a>'
    return (f'<figure class="ev-ph"><div class="g-ph g-ph-32">{img_tag(p, "g-img", alt, sizes=SIZES_EVENT)}</div>'
            f'<figcaption>{credit(p, short=True)}{src}</figcaption></figure>')

def svg_event_map(M, PV, events):
    """イベントページの地図：イベントのある県を明るくし、県の中心に件数の丸を置く。丸を押すとその県で絞り込む"""
    cnt = {}
    for e in events:
        for x in e["province_ids"]:
            cnt.setdefault(x, []).append(e["id"].lower())
    s = []
    for pid, g in M["provinces"].items():
        on = pid in cnt
        s.append(f'<path class="mp-pv{" is-ev" if on else ""}" data-pid="{pid}" d="{g["d_lo"]}"/>')
    for r in REGION_INFO:
        if r in M["regions"]:
            s.append(f'<path class="mp-rg" d="{M["regions"][r]["d"]}"/>')
    for pid, ids in sorted(cnt.items(), key=lambda kv: -M["provinces"][kv[0]]["rep"][1]):
        x, y = M["provinces"][pid]["rep"]
        name = PV[pid]["name_ja"]
        s.append(f'<g class="ev-mk" data-pid="{pid}" data-ids="{" ".join(ids)}" role="button" tabindex="0" aria-label="{E(name)}のイベントで絞り込む">'
                 f'<title>{E(name)}</title><circle cx="{x}" cy="{y}" r="17"/><text x="{x}" y="{y + 6}">{len(ids)}</text></g>')
    return (f'<svg class="mp mp-ev" viewBox="0 0 {M["vw"]} {M["vh"]}" role="img" aria-label="イベントの開催地の地図">'
            + "".join(s) + "</svg>")

EVENTS_JS = r"""
(function(){
  // タイ時間の今日（YYYY-MM-DD）
  var today=new Date(Date.now()+7*3600e3).toISOString().slice(0,10);
  function days(a,b){return Math.round((Date.parse(b)-Date.parse(a))/864e5);}
  function md(d){return (+d.slice(5,7))+'/'+(+d.slice(8,10));}
  window.tkEvBadge=function(c){
    var st=c.getAttribute('data-start'),en=c.getAttribute('data-end'),est=c.getAttribute('data-est')==='1',b=c.querySelector('.ev-badge');
    if(!b)return;
    var t='',cls='';
    if(st<=today){ if(est){t='例年この時期';cls='is-est';} else {t=(en===today?'今日まで':'開催中・'+md(en)+'まで');cls='is-now';} }
    else { var n=days(today,st); if(est){return;} else {t=(n===1?'明日から':'あと'+n+'日');cls=n<=14?'is-soon':'';} }
    b.textContent=t;b.className='ev-badge '+cls;b.hidden=false;
  };
  window.tkToday=today;
})();
"""

EVENTS_PAGE_JS = r"""
(function(){
  var list=document.getElementById('evList');if(!list)return;
  var today=window.tkToday,cards=[].slice.call(list.querySelectorAll('.ev-card'));
  cards=cards.filter(function(c){if(c.getAttribute('data-end')<today){c.remove();return false;}return true;});
  cards.forEach(window.tkEvBadge);
  // 開催中 → 月ごと に並べ直す
  var groups={},order=[];
  cards.forEach(function(c){
    var st=c.getAttribute('data-start'),k=st<=today?'now':st.slice(0,7);
    if(!groups[k]){groups[k]=[];order.push(k);}groups[k].push(c);
  });
  order.sort(function(a,b){return a==='now'?-1:b==='now'?1:a<b?-1:1;});
  if(groups.now)groups.now.sort(function(a,b){return a.getAttribute('data-end')<b.getAttribute('data-end')?-1:1;});   // 開催中は終わりが近い順
  list.innerHTML='';
  order.forEach(function(k){
    var sec=document.createElement('section');sec.className='ev-grp';
    var h=document.createElement('h2');h.className='ev-grp-h';
    h.textContent=k==='now'?'開催中':(+k.slice(0,4))+'年'+(+k.slice(5,7))+'月';
    sec.appendChild(h);groups[k].forEach(function(c){sec.appendChild(c);});list.appendChild(sec);
  });
  if(!cards.length)list.innerHTML='<p class="g-lead">これから開催のイベントは準備中です。</p>';
  // 地図：終わったイベントだけの県は消す
  var live={};cards.forEach(function(c){live[c.id]=1;});
  document.querySelectorAll('.ev-mk').forEach(function(m){
    var ids=m.getAttribute('data-ids').split(' ').filter(function(i){return live[i];});
    if(!ids.length){m.remove();var pv=document.querySelector('.mp-ev .mp-pv[data-pid="'+m.getAttribute('data-pid')+'"]');pv&&pv.classList.remove('is-ev');return;}
    m.querySelector('text').textContent=ids.length;
  });
  // 絞り込み（地域ボタン・地図の丸）
  var chips=[].slice.call(document.querySelectorAll('.ev-chip')),info=document.getElementById('evFilter');
  function apply(kind,val,label){
    cards.forEach(function(c){
      var ok=!val||(kind==='region'?(' '+c.getAttribute('data-regions')+' ').indexOf(' '+val+' ')>=0:(' '+c.getAttribute('data-pids')+' ').indexOf(' '+val+' ')>=0);
      c.hidden=!ok;
    });
    list.querySelectorAll('.ev-grp').forEach(function(g){g.hidden=!g.querySelector('.ev-card:not([hidden])');});
    chips.forEach(function(b){b.classList.toggle('is-on',kind==='region'?b.getAttribute('data-region')===(val||''):!val&&!b.getAttribute('data-region'));});
    document.querySelectorAll('.ev-mk').forEach(function(m){m.classList.toggle('is-on',kind==='pid'&&m.getAttribute('data-pid')===val);});
    if(info){info.hidden=kind!=='pid'||!val;if(kind==='pid'&&val)info.querySelector('span').textContent=label+'のイベント';}
  }
  chips.forEach(function(b){b.addEventListener('click',function(){apply('region',b.getAttribute('data-region'));});});
  info&&info.querySelector('button').addEventListener('click',function(){apply('region','');});
  document.querySelectorAll('.ev-mk').forEach(function(m){
    function go(){apply('pid',m.getAttribute('data-pid'),m.querySelector('title').textContent);document.getElementById('evTop').scrollIntoView({behavior:'smooth'});}
    m.addEventListener('click',go);
    m.addEventListener('keydown',function(e){if(e.key==='Enter'||e.key===' '){e.preventDefault();go();}});
  });
  // #ev-xxxx で来た時はそのイベントへ
  if(location.hash){var t=document.getElementById(location.hash.slice(1));if(t){t.classList.add('is-hl');setTimeout(function(){t.scrollIntoView();},0);}}
})();
"""

# 県ページの「この県のイベント」：終わったものはJSで隠し、1件も残らなければ見出しごと隠す
PROV_EVENTS_JS = r"""
(function(){
  var sec=document.getElementById('pvEvents');if(!sec)return;
  sec.querySelectorAll('.ev-mini').forEach(function(c){if(c.getAttribute('data-end')<window.tkToday)c.remove();else window.tkEvBadge(c);});
  if(!sec.querySelector('.ev-mini'))sec.remove();
})();
"""

def prov_events_html(p, events):
    mine = [e for e in events if p["id"] in e["province_ids"]]
    if not mine:
        return ""
    lis = "".join(f'<a class="ev-mini" href="/{GUIDE_ROOT}/events/#{e["id"].lower()}" data-start="{e["start"]}" data-end="{e["end"]}" data-est="{1 if e["certainty"] == "例年" else 0}">'
                  f'<span class="ev-when">{ev_when(e)}</span><span class="ev-badge" hidden></span>'
                  f'<b>{E(e["name_ja"])}</b><span class="ev-mini-p">{E(e["venue"] or e["place"])}</span></a>' for e in mine)
    return (f'<section class="g-sec" id="pvEvents"><h2 class="g-h2">{E(p["name_ja"])}のイベント</h2><div class="ev-minis">{lis}</div>'
            f'<p class="g-back"><a href="/{GUIDE_ROOT}/events/">タイのイベントカレンダーを見る ›</a></p></section>')

# ----- TakaTobi トップ（/index.html）の「もうすぐ開催」 -----
# トップは手書きのページなので、印の間だけを毎回作り直す（印が無ければ #apps の前に入れる）
TOP_START = "<!-- TAKATOBI-EVENTS:START（tools/build_guide.py が自動で作る部分。ここは手で直さない） -->"
TOP_END = "<!-- TAKATOBI-EVENTS:END -->"
TOP_MAX = 24   # トップに埋め込む候補の数（終わったものはJSで隠すので多めに。年末のように短い催しが重なっても足りるよう24件）

def top_when(e):
    """トップのカード用の短い日付（12/29（火）〜31（木））。横に2〜3つ並べても折り返しにくいように年を省く"""
    if e["certainty"] == "例年" and e["date_label"]:
        return E(e["date_label"])
    a, b = datetime.date.fromisoformat(e["start"]), datetime.date.fromisoformat(e["end"])
    w = f"{a.month}/{a.day}（{WD[a.weekday()]}）"
    if a != b:
        w += "〜" + (f"{b.month}/" if (a.year, a.month) != (b.year, b.month) else "") + f"{b.day}（{WD[b.weekday()]}）"
    note = {"見込み": "日程は見込み", "要確認": "日程は要確認"}.get(e["certainty"], e["date_label"])
    return w + (f'<small>{E(note)}</small>' if note else "")

def top_events_block(events, PV, guide=""):
    today = datetime.date.today().isoformat()
    cand = [e for e in events if e["end"] >= today][:TOP_MAX]
    cards = []
    for e in cand:
        place = e["place"] or "・".join(PV[x]["name_ja"] for x in e["province_ids"]) or "全国"
        cards.append(f'<a class="te-card" href="/{GUIDE_ROOT}/events/#{e["id"].lower()}" data-start="{e["start"]}" data-end="{e["end"]}" data-est="{1 if e["certainty"] == "例年" else 0}" hidden>'
                     f'<span class="te-tx"><span class="ev-badge" hidden></span><span class="te-when">{top_when(e)}</span>'
                     f'<b class="te-name">{E(e["name_ja"])}</b><span class="te-place">{E(place)}</span></span></a>')
    css = """<style>
.te{max-width:820px;margin:0 auto;padding:56px 24px 8px;box-sizing:border-box}
.te-lbl{margin:0 0 12px;font-size:13px;letter-spacing:.4em;color:#D9B26A}
.te-h{margin:0 0 20px;font-family:'Shippori Mincho',serif;font-weight:800;font-size:36px;line-height:1.4}
.te-list{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}
.te-card{display:flex;flex-direction:column;overflow:hidden;background:#151D33;border:1px solid rgba(217,178,106,.35);border-radius:14px;text-decoration:none;color:#F5EBDD;transition:transform .2s}
.te-card[hidden],.te [hidden]{display:none}
.te-tx{display:flex;flex-direction:column;gap:4px;min-width:0;padding:14px 16px 16px}
.te-card:hover{transform:translateY(-3px);color:#F5EBDD;border-color:#D9B26A}
.te-card.is-next{border-color:#D9B26A;background:linear-gradient(135deg,#1E2744,#151D33)}
.te-when{font-size:13px;color:#D9B26A}.te-when small{display:block;color:#CFC6B8}
.te-name{font-family:'Shippori Mincho',serif;font-weight:800;font-size:18px;line-height:1.45}
.te-place{font-size:12px;color:#CFC6B8}
.te .ev-badge{align-self:flex-start;font-size:11px;font-weight:700;padding:2px 10px;border-radius:999px;background:rgba(217,178,106,.18);color:#D9B26A}
.te .ev-badge.is-now{background:#D9B26A;color:#0E1424}.te .ev-badge.is-soon{background:#C0563F;color:#fff}.te .ev-badge.is-est{background:transparent;border:1px dashed rgba(217,178,106,.5)}
.te-more{display:inline-block;margin-top:18px;padding:10px 22px;border:1px solid #D9B26A;border-radius:999px;color:#D9B26A;text-decoration:none;font-size:14px}
.te-more:hover{background:#D9B26A;color:#0E1424}
@media (max-width:640px){.te{padding:40px 20px 0}.te-h{font-size:27px}.te-list{grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}.te-tx{padding:12px 12px 14px}.te-name{font-size:15px}.te-card.is-next{grid-column:1/-1}.te-card.is-next .te-tx{padding:16px}.te-card.is-next .te-name{font-size:21px}.te-card.is-pc{display:none}}
.tg-lead{margin:0 0 20px;font-size:15px;line-height:1.9;color:#EDE3D3;line-break:strict}
@supports (word-break:auto-phrase){.tg-lead{word-break:auto-phrase}}
.tg-nw{display:inline-block}
.tg-regs{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}
.tg-reg{display:flex;flex-direction:column;gap:2px;padding:16px 18px;background:#151D33;border:1px solid rgba(217,178,106,.35);border-radius:14px;text-decoration:none;color:#F5EBDD;transition:transform .2s}
.tg-reg:hover{transform:translateY(-3px);color:#F5EBDD;border-color:#D9B26A}
.tg-en{font-family:'Cormorant Garamond',serif;font-weight:600;font-size:13px;letter-spacing:.2em;color:#D9B26A}
.tg-reg b{font-family:'Shippori Mincho',serif;font-weight:800;font-size:19px;line-height:1.45}
.tg-n{font-size:12px;color:#CFC6B8}
@media (max-width:640px){.tg-lead{font-size:14px}.tg-regs{grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}.tg-reg{padding:12px 14px}.tg-reg b{font-size:16px}}
</style>"""
    js = "<script>" + EVENTS_JS + r"""
(function(){
  var today=window.tkToday,cs=[].slice.call(document.querySelectorAll('.te-card')).filter(function(c){return c.getAttribute('data-end')>=today;});
  // いちばん近い「これから始まる」イベント（日程が決まっているもの優先）を大きく、その次に開催中・これからを並べる
  var up=cs.filter(function(c){return c.getAttribute('data-start')>today;});
  var next=up.filter(function(c){return c.getAttribute('data-est')!=='1';})[0]||up[0];
  var now=cs.filter(function(c){return c.getAttribute('data-start')<=today&&c.getAttribute('data-est')!=='1';});
  now.sort(function(a,b){return a.getAttribute('data-end')<b.getAttribute('data-end')?-1:1;});   // 終わりが近い順
  var pick=[];if(next)pick.push(next);
  now.concat(up).forEach(function(c){if(pick.length<6&&pick.indexOf(c)<0)pick.push(c);});
  var box=document.querySelector('.te-list');
  pick.forEach(function(c,i){c.hidden=false;if(i===0&&c===next)c.classList.add('is-next');if(i===5)c.classList.add('is-pc');window.tkEvBadge(c);box.appendChild(c);});
  if(!pick.length)document.getElementById('events').hidden=true;
})();
</script>"""
    return (f'{TOP_START}\n{css}\n{guide}<section id="events" class="te">\n'
            f'<p class="te-lbl">EVENTS IN THAILAND</p>\n<h2 class="te-h">もうすぐ開催の<br class="e-brm">タイのイベント</h2>\n'
            f'<div class="te-list">{"".join(cards)}</div>\n'
            f'<a class="te-more" href="/{GUIDE_ROOT}/events/">イベントカレンダー（一覧・地図）を見る ›</a>\n</section>\n{js}\n{TOP_END}')

def top_guide_block(data):
    """トップページの「タイ77都県 観光ガイド」の欄：地域ごとのボタン（県の数はマスターから）とガイドのトップへのボタン"""
    provs = data["provinces"]
    regs = []
    for rg in data["regions"]:
        r = rg["name"]; members = [p for p in provs if p["region"] == r]
        if r not in REGION_INFO or not any(p["has_page"] for p in members):
            continue
        slug, en = REGION_INFO[r]
        regs.append(f'<a class="tg-reg" href="/{GUIDE_ROOT}/{slug}/"><span class="tg-en">{en}</span>'
                    f'<b>{re.sub(r"（(.+)）", r'<span class="tg-nw">（\1）</span>', E(r))}</b><span class="tg-n">{len(members)}{ken(members)}</span></a>')
    return (f'<section id="guide" class="te tg">\n<p class="te-lbl">THAILAND TRAVEL GUIDE</p>\n'
            f'<h2 class="te-h">タイ{len(provs)}都県の<br class="e-brm">観光ガイド</h2>\n'
            f'<p class="tg-lead">県ごとの見どころ・観光スポット・アクセス・泊まるエリアを、地図から探せます。'
            f'観光スポットは{len(data["spots"])}か所を紹介しています。</p>\n'
            f'<div class="tg-regs">{"".join(regs)}</div>\n'
            f'<a class="te-more" href="/{GUIDE_ROOT}/">地図から県を選ぶ ›</a>\n</section>\n')

def update_top_page(site, data):
    path = os.path.join(site, "index.html")
    src = open(path, encoding="utf-8").read()
    PV = {p["id"]: p for p in data["provinces"]}
    block = top_events_block(data["events"], PV, top_guide_block(data))
    if TOP_START in src and TOP_END in src:
        a = src.index(TOP_START); b = src.index(TOP_END) + len(TOP_END)
        new = src[:a] + block + src[b:]
    else:
        m = re.search(r'\n(\s*)<section id="apps"', src)
        if not m:
            raise SystemExit("トップページ（index.html）に <section id=\"apps\"> が見つかりません")
        new = src[:m.start()] + "\n\n" + block + "\n" + src[m.start():]
    new = re.sub(r"<!-- TAKATOBI-GA:START -->[\s\S]*?<!-- TAKATOBI-GA:END -->",
                 lambda m: "<!-- TAKATOBI-GA:START -->\n" + ga_tag() + "<!-- TAKATOBI-GA:END -->", new)
    if new != src:
        with open(path, "w", encoding="utf-8") as f:
            f.write(new)
        return True
    return False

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

    def pimg(p):   # 県ページの上の写真と同じもの（共有時の表示用）：県の写真、なければ写真のある最初のスポット
        if p.get("photo_id") in P:
            return P[p["photo_id"]]["src"]
        x = next((SP[i] for i in sorted(p.get("spot_ids") or []) if i in SP and SP[i]["photo_ids"]), None)
        return main_photo(x)["src"] if x and main_photo(x) else ""

    # --- 地域ガイド（/thailand/）：地図＋地域ごとの県名ボタン ---
    provs = data["provinces"]
    PV = {p["id"]: p for p in provs}
    default_img = pimg(PV["TH-10"]) if "TH-10" in PV else ""   # ガイドのトップ・イベントの共有用写真（バンコク都の写真）
    M = json.load(open(MAP_JSON, encoding="utf-8"))
    C = json.load(open(CLIMATE_JSON, encoding="utf-8"))
    ST = json.load(open(STATS_JSON, encoding="utf-8"))
    region_names = [r["name"] for r in data["regions"]]
    for r in region_names:
        if r not in REGION_INFO or r not in M["regions"]:
            raise SystemExit(f"地域「{r}」の地図・URL設定がありません（REGION_INFO / tools/map/thailand_map.json）")
    for r in region_names:   # 地図データの地域分けとExcelの地域分けが同じか確認
        if sorted(M["regions"][r]["ids"]) != sorted(p["id"] for p in provs if p["region"] == r):
            raise SystemExit(f"地域「{r}」の県の組み合わせが地図データと違います。tools/make_map_data.py で地図データを作り直してください")
    clash = {v[0] for v in REGION_INFO.values()} & {p["slug"] for p in provs}
    if clash:
        raise SystemExit(f"地域ページと県ページのURLが重なっています: {sorted(clash)}")
    region_pages = {r for r in region_names if any(p["has_page"] for p in provs if p["region"] == r)}
    regs = []
    for rg in data["regions"]:
        r = rg["name"]
        members = [p for p in provs if p["region"] == r]
        pub = [p for p in members if p["has_page"]]
        if r in region_pages:
            slug = REGION_INFO[r][0]
            btns = "".join(f'<a class="g-pbtn" data-pid="{p["id"]}" href="/{GUIDE_ROOT}/{p["slug"]}/">{E(p["name_ja"])}</a>' for p in pub)
            btns += "".join(f'<span class="g-pbtn is-off" data-pid="{p["id"]}">{E(p["name_ja"])}</span>' for p in members if not p["has_page"])
            regs.append(f'<section class="g-treg"><h2 class="g-treg-h"><a href="/{GUIDE_ROOT}/{slug}/">{E(r)}<span class="g-treg-n">{len(members)}{ken(members)}</span><span class="g-treg-go">地域ページ ›</span></a></h2>'
                        f'<div class="g-pbtns">{btns}</div></section>')
        else:
            regs.append(f'<section class="g-treg is-off"><h2 class="g-treg-h"><span>{E(r)}<span class="g-treg-n">{len(members)}{ken(members)}・準備中</span></span></h2></section>')
    pending = [p for p in provs if p["region"] not in region_names]
    pend_html = ""
    if pending:
        chips = "".join(f'<span class="g-chip">{E(p["name_ja"])}</span>' for p in pending)
        pend_html = (f'<details class="g-pending"><summary>地域区分を照合中の都県（{len(pending)}）</summary>'
                     f'<div class="g-chips">{chips}</div></details>')
    body = f'''<section class="g-wrap g-intro">
  <p class="g-lbl">THAILAND TRAVEL GUIDE</p>
  <h1 class="g-h1">タイ77都県<br class="g-brm">観光ガイド</h1>
  <p class="g-lead">北部・東北部・中部・東部・西部・南部。地図で地域を選ぶか、下の県名から選んでください。</p>
  <a class="g-btn" href="/{GUIDE_ROOT}/events/">タイのイベントカレンダーを見る ›</a>
</section>
<div class="g-wrap g-top"><div class="g-map">{svg_top_map(M, PV, region_pages)}</div><div class="g-tregs">{"".join(regs)}</div></div>
<div class="g-wrap">{pend_html}</div>'''
    write("index.html", page(f"タイ観光ガイド｜77都県の観光スポットを地図から探す｜TakaTobi",
                             f"タイ全77都県の観光スポット{len(data['spots'])}か所を、地図と地域から探せる観光ガイド。県ごとに見どころ・アクセス・気候・泊まるエリアをまとめています。タイ在住のタイランド・スペシャリストが運営。",
                             body, [("/", "TakaTobi"), (None, "タイ観光ガイド")], footer_html, "", default_img))

    # --- 地域ページ（/thailand/<地域>/）：拡大地図＋県カード ---
    for rg in data["regions"]:
        r = rg["name"]
        if r not in region_pages:
            continue
        slug, en = REGION_INFO[r]
        members = [p for p in provs if p["region"] == r]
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
        map_svg, map_leg = svg_region_map(M, PV, r)
        body = f'''<section class="g-wrap g-intro">
  <p class="g-lbl">{en}</p>
  <h1 class="g-h1">{E(r)}</h1>
  <p class="g-lead">{len(members)}{ken(members)}。地図か下の一覧から県を選んでください。</p>
</section>
<div class="g-wrap"><div class="g-map g-map-reg">{map_svg}</div>{map_leg}
<section class="g-sec"><h2 class="g-h2">{E(r)}の{ken(members)}</h2><div class="g-region-b">{"".join(lis)}</div></section>
<p class="g-back"><a href="/{GUIDE_ROOT}/">‹ タイ観光ガイド（地図）へ戻る</a></p></div>'''
        write(f"{slug}/index.html", page(f"タイ{r}の観光ガイド｜{len(members)}{ken(members)}の見どころを地図から探す｜TakaTobi",
                                         f"タイ{r}の{len(members)}{ken(members)}（{'・'.join(short_pref(m) for m in members[:6])}{'など' if len(members) > 6 else ''}）の観光ガイド。地図か一覧から県を選んで、観光スポット・アクセス・気候を調べられます。",
                                         body, [("/", "TakaTobi"), (f"/{GUIDE_ROOT}/", "タイ観光ガイド"), (None, r)], footer_html,
                                         f"{slug}/", next((pimg(m) for m in members if pimg(m)), default_img)))

    # --- イベントカレンダー（/thailand/events/）：地図＋一覧 ---
    evs = data["events"]
    if evs:
        regs_ev = []
        for r in REGION_INFO:
            n = r.replace("（イサーン）", "")
            if any(PV[x]["region"] == r for e in evs for x in e["province_ids"]):
                regs_ev.append(n)
        if any(not e["province_ids"] for e in evs):
            regs_ev.append("全国")
        chips = '<button type="button" class="ev-chip is-on" data-region="">すべて</button>' + "".join(
            f'<button type="button" class="ev-chip" data-region="{E(n)}">{E(n)}</button>' for n in regs_ev)
        cards = "".join(ev_card(e, PV, data["booking"], S, None, P) for e in evs)
        trav = [b for b in data["booking"] if not b["province_id"]]
        body = f'''<section class="g-wrap g-intro">
  <p class="g-lbl">EVENTS IN THAILAND</p>
  <h1 class="g-h1">タイの<br class="g-brm">イベントカレンダー</h1>
  <p class="g-lead">タイ各地の祭り・フェス・アートイベントを、開催の近い順にまとめています。地図の丸を押すと、その県のイベントだけを表示します。県名から観光ガイドや宿・ツアー・移動の予約にも進めます。</p>
</section>
<div class="g-wrap ev-top" id="evTop">
<div class="g-map ev-map">{svg_event_map(M, PV, evs)}</div>
<div class="ev-main">
<div class="ev-chips" role="group" aria-label="地域で絞り込む">{chips}</div>
<p class="ev-filter" id="evFilter" hidden><span></span><button type="button">すべて表示</button></p>
<div id="evList">{cards}</div>
<p class="g-note">日程・内容は主催者の発表で変わることがあります。「日程未発表・例年の時期」は前年までの実績からの目安です。お出かけ前に公式情報をご確認ください。</p>
{AD_NOTE}
{f'<section class="g-sec ev-trav"><h2 class="g-h3">タイ国内の移動の予約</h2><div class="g-bks">{book_buttons(trav)}</div></section>' if trav else ""}
</div></div>'''
        write("events/index.html", page(f"タイのイベント・祭りカレンダー{ev_years(evs)}｜TakaTobi",
                                        f"タイ各地の祭り・フェス・アートイベント{ev_years(evs)}を開催の近い順に一覧で紹介。日程・会場・出典つきで、地図からも探せます。県の観光ガイドや宿・ツアーの予約にも進めます。",
                                        body, [("/", "TakaTobi"), (f"/{GUIDE_ROOT}/", "タイ観光ガイド"), (None, "イベントカレンダー")], footer_html, "events/", default_img))

    def rcrumb(p):   # パンくずの地域（地域ページがある時だけ）
        return [(f"/{GUIDE_ROOT}/{REGION_INFO[p['region']][0]}/", p["region"])] if p["region"] in region_pages else []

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
                ("旅のスタイル", p["travel"]), ("注意点", p["notes"])]
        info_html = "".join(f'<div class="g-info"><h3>{E(h)}</h3><p>{nl(v)}</p></div>' for h, v in info if v)
        # --- 予約ボタン（14_予約リンク）：アクセス・泊まるエリア・観光スポットの中にそれぞれ出す ---
        mine = [b for b in data["booking"] if b["province_id"] == p["id"]]
        hotels = [b for b in mine if b["kind"] == "ホテル"]
        tours = interleave([b for b in mine if b["kind"] == "ツアー"])
        moves = [b for b in mine if b["kind"] == "移動"]
        g12_used = False
        acc_rows = []
        for a in p["access"]:
            bs = []
            if moves and p["id"] != "TH-10" and "バンコク" in a["from"]:   # バンコク発の行に、この県行きの12Go
                bs += moves; g12_used = True
            bs += [official_link(x) for x in a["booking"]]
            tf = " ／ ".join(f"{k}：{E(v)}" for k, v in (("所要時間", a["time"]), ("運賃", a["fare"])) if v)
            acc_rows.append(f'<tr><th><span class="g-acc-od"><span class="g-acc-pl">{E(a["from"])}</span>'
                            f'<span class="g-acc-ar" aria-label="から">→</span><span class="g-acc-pl">{E(a["to"])}</span></span>'
                            f'<span class="g-acc-md">{E(a["mode"])}</span></th>'
                            f'<td>{f"""<p class="g-acc-nt">※{E(a["note"])}</p>""" if a["note"] else ""}{nl(a["route"])}'
                            f'{f"""<div class="g-muted g-small">{tf}</div>""" if tf else ""}'
                            f'{bk_block(bs, "予約・公式サイト")}</td></tr>')
        acc_more = ""
        if moves and not g12_used:
            lab = f'バンコクから地方へ（{E(moves[0]["service"])}）' if p["id"] == "TH-10" else "バス・列車・フェリーの予約"
            acc_more = bk_block(moves, lab, wide=True)
        acc_html = (f'<section class="g-sec"><h2 class="g-h2">アクセス</h2><table class="g-tbl g-acc">{"".join(acc_rows)}</table>{acc_more}'
                    f'<p class="g-note">所要時間・運賃・便は変わります。旅行前に運行会社などの最新情報をご確認ください。</p></section>') if (acc_rows or acc_more) else ""
        # ホテル：エリア名に地名が入っていればそのエリアへ。どのエリア名にも当たらないもの（県全体の検索など）はすべてのエリアへ
        hkey = lambda x: re.sub(r"のホテルを探す$", "", x["name"])
        match = {h["area"]: [x for x in hotels if hkey(x) and hkey(x) in h["area"]] for h in p["stay"]}
        rest_h = [x for x in hotels if not any(x in v for v in match.values())]
        shown = set()
        stay = []
        for h in p["stay"]:
            hb = match[h["area"]] + rest_h   # 県全体のホテル検索はどのエリアにも出す
            shown.update(id(x) for x in hb)
            stay.append(f'<div class="g-info"><h3>{E(h["area"])}</h3><p>{nl(h["desc"])}</p>'
                        + (f'<a class="g-btn" href="{E(h["url"])}" target="_blank" rel="sponsored noopener">{E(h["service"])}で宿を探す</a>' if h["url"] else "")
                        + bk_block(hb, "ホテルを探す") + '</div>')
        left = [x for x in hotels if id(x) not in shown]
        stay_more = bk_block(left, "ホテルを探す" if not stay else "ほかのエリアのホテル", wide=True)
        stay_html = (f'<section class="g-sec"><h2 class="g-h2">泊まるエリアの目安</h2>'
                     + (f'<div class="g-infos">{"".join(stay)}</div>' if stay else "") + stay_more
                     + ('<p class="g-note">エリアの特徴をもとにした編集上の目安です。個別のホテルを評価・推薦するものではありません。</p>' if stay else "")
                     + '</section>') if (stay or stay_more) else ""
        tours_html = (f'<div class="g-tours" id="tours"><h3 class="g-h3">{E(p["name_ja"])}のツアー・体験</h3>{bk_block(tours, "予約サイト", one=True)}</div>') if tours else ""
        rel = "".join(f'<li><a href="{E(c["url"])}" target="_blank" rel="noopener">{E(c["title"])}</a> <span class="g-muted">{E(c["media"])}</span></li>' for c in p["related"])
        rel_html = f'<section class="g-sec"><h2 class="g-h2">関連する記事・SNS</h2><ul class="g-list">{rel}</ul></section>' if rel else ""
        hero_html = (f'<figure class="g-hero"><div class="g-ph g-ph-hero">{img_tag(hero, "g-img", hero_label, eager=True, sizes=SIZES_WIDE)}</div>'
                     f'<span class="g-pill">{E(hero_label)}　{credit(hero, short=True)}</span></figure>') if hero else ""
        body = f'''{hero_html}
<section class="g-wrap g-intro g-intro-p">
  <p class="g-lbl">{E(p["region"])}　/　{E(p["name_en"].upper())}</p>
  <h1 class="g-h1">{E(p["name_ja"])}<span class="g-th g-th-l">{E(p["name_th"])}</span></h1>
  <p class="g-catch">{E(p["title"])}</p>
  <p class="g-lead">{nl(p["overview"])}</p>
</section>
<div class="g-wrap">
<section class="g-sec"><h2 class="g-h2">観光スポット</h2><div class="g-scards">{"".join(cards)}</div>{tours_html}</section>
{prov_events_html(p, data["events"])}
<section class="g-sec"><h2 class="g-h2">{E(p["name_ja"])}を知る</h2><div class="g-infos">{info_html}</div></section>
{stats_html(p, ST)}
{climate_html(p, C, PV)}
{acc_html}{stay_html}{rel_html}
<section class="g-sec g-srcs"><h2 class="g-h3">情報源</h2><ul class="g-list g-small">{src_list(p["source_ids"] + [i for a in p["access"] for i in a["source_ids"] if i not in p["source_ids"]], S)}</ul>
{f'<p class="g-muted g-small">最終更新：{E(p["updated"])}</p>' if p["updated"] else ""}</section>
</div>'''
        write(f'{p["slug"]}/index.html', page(*prov_seo(p, spots, acc_html, stay_html), body,
                                              [("/", "TakaTobi"), (f"/{GUIDE_ROOT}/", "タイ観光ガイド"), *rcrumb(p), (None, p["name_ja"])], footer_html,
                                              f'{p["slug"]}/', pimg(p) or default_img))

        for x in spots:
            ph = [P[i] for i in x["photo_ids"]]
            if ph:
                figs = "".join(f'<figure class="g-fig {"g-fig-main" if q["role"] == "main" else "g-fig-sub"}">'
                               f'<div class="g-ph g-ph-fit">{img_tag(q, "g-img-fit", q["title"], eager=(q["role"] == "main"), sizes=SIZES_WIDE if q["role"] == "main" else SIZES_SUB)}</div>{credit(q)}</figure>'
                               for q in ph)
                gal = f'<div class="g-gal">{figs}</div>'
            else:
                gal = f'<div class="g-gal"><figure class="g-fig g-fig-main"><div class="g-ph g-ph-fit is-fb">{img_tag(None, "g-img-fit", "")}</div></figure></div>'
            others = "".join(f'<a class="g-mini" href="/{GUIDE_ROOT}/{p["slug"]}/{o["id"].lower()}/"><div class="g-ph g-ph-32">{img_tag(main_photo(o), "g-img", o["name_ja"], sizes=SIZES_MINI)}</div><span>{E(o["name_ja"])}</span></a>'
                             for o in spots if o["id"] != x["id"])
            fee = '<p class="g-note">料金・営業時間・開催日は変わることがあります。訪問前に公式情報で最新の内容をご確認ください。</p>'
            more = "".join(f'\n<div class="g-info"><h3>{h}</h3><p>{nl(x[k])}</p></div>'
                           for k, h in (("access", "行き方"), ("price", f'料金・時間の目安{"（" + E(x["price_when"]) + "調べ）" if x.get("price_when") else ""}'),
                                        ("duration", "所要時間の目安"), ("tips", "服装・注意点")) if x.get(k))
            ig = f' <a class="g-btn" href="{E(x["ig_url"])}" target="_blank" rel="noopener">インスタの写真カードで見る ↗</a>' if x.get("ig_url") else ""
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
<div class="g-info"><h3>所在地</h3><p>{E(x["area"])}</p>{map_link(x, p)}</div>{more}
</div>{fee}{official}{ig}</section>{spot_details_html(x)}{spot_visit_html(x)}
<section class="g-sec"><h2 class="g-h2">{E(p["name_ja"])}のほかのスポット</h2><div class="g-minis">{others}</div>
<p class="g-back"><a href="/{GUIDE_ROOT}/{p["slug"]}/">← {E(p["name_ja"])}の観光ガイドへ</a></p></section>
<section class="g-sec g-srcs"><h2 class="g-h3">情報源</h2><ul class="g-list g-small">{src_list(x["source_ids"], S)}</ul></section>
</div>'''
            write(f'{p["slug"]}/{x["id"].lower()}/index.html',
                  page(*spot_seo(x, p), body,
                       [("/", "TakaTobi"), (f"/{GUIDE_ROOT}/", "タイ観光ガイド"), *rcrumb(p), (f"/{GUIDE_ROOT}/{p['slug']}/", p["name_ja"]), (None, x["name_ja"])],
                       footer_html, f'{p["slug"]}/{x["id"].lower()}/', (main_photo(x) or {}).get("src") or pimg(p) or default_img,
                       spot_ld(x, p, f'{SITE_URL}/{GUIDE_ROOT}/{p["slug"]}/{x["id"].lower()}/', (main_photo(x) or {}).get("src"))))
    return written

# ===== プライバシーポリシー（/privacy/） ==========================
PRIVACY_DATE = "2026年12月25日"   # 内容を変えたら、この日付も直す
CONTACT_MAIL = "takatobi.th@gmail.com"

def privacy_body():
    def a(h, t):
        return f'<a href="{h}" target="_blank" rel="noopener">{t}</a>'
    secs = [
        ("基本方針", ["TakaTobi（以下「運営者」）は、ウェブサイト「TakaTobi」（https://takatobi.jp/、以下「本サイト」）を見てくださる方の情報を、次のとおり取り扱います。",
                  f"「指さしタイ」など、運営者のアプリでの取り扱いは、各アプリのプライバシーポリシーをご覧ください（{a('https://yubisashi.takatobi.jp/privacy.html', '指さしタイのプライバシーポリシー')}）。"]),
        ("取得する情報", ["本サイトには、会員登録や、お名前・メールアドレスなどを入力していただく欄はありません。",
                    "お問い合わせのメールをいただいた場合は、メールアドレスとお問い合わせの内容を、お返事のためだけに使います。"]),
        ("アクセス解析とCookieについて", ["本サイトでは、どのページがよく見られているかを知り、内容の改善に役立てるため、Google LLCが提供する「Googleアナリティクス」を使っています。",
                    "GoogleアナリティクスはCookieなどを使って、見たページ、どこから来たか、おおよその地域、押した外部リンク、端末やブラウザの種類などの情報を集め、Googleへ送信します。運営者が、この情報からお名前や連絡先など、個人を特定することはありません。広告の表示に使うための機能（Googleシグナル、広告のパーソナライズ）は、本サイトの計測では使わない設定にしています。",
                    f"Googleでの情報の扱いは、{a('https://policies.google.com/technologies/partner-sites?hl=ja', 'Googleのサービスを使用するサイトやアプリから収集した情報のGoogleによる使用')}をご確認ください。",
                    f"計測されたくない場合は、ブラウザの設定でCookieを無効にするか、{a('https://tools.google.com/dlpage/gaoptout?hl=ja', 'Googleアナリティクス オプトアウト アドオン')}（パソコンのブラウザ用）をお使いください。無効にしても、本サイトはそのままご覧いただけます。"]),
        ("そのほかの外部サービス", ["文字の表示に「Google Fonts」、サイトの公開に「GitHub Pages」を使っています。ページを開くと、表示に必要な通信のため、IPアドレスなどの情報がそれぞれの会社（Google LLC、GitHub, Inc.）へ送られます。",
                    "本サイトには、予約サイト、Amazon、SNS、Googleマップなど、外部サイトへのリンクがあります。リンク先での情報の扱いは、それぞれのサイトの方針をご確認ください。"]),
        ("広告リンクについて", ["本サイトは、Klookや12Goなどのアフィリエイトプログラムを利用しています。「広告」と表示したリンクから予約や購入をされると、運営者が紹介料を受け取ることがあります。リンク先では、紹介元を確かめるためにCookieなどが使われる場合があります。"]),
        ("第三者への提供", ["お問い合わせでいただいた情報は、法令に基づく場合を除き、ご本人の同意なく第三者に渡すことはありません。"]),
        ("お問い合わせ", [f'本サイトの情報の取り扱いについてのご質問や、お問い合わせでいただいた情報の開示・訂正・削除のご希望は、次のメールアドレスまでご連絡ください。<br><a href="mailto:{CONTACT_MAIL}">{CONTACT_MAIL}</a>']),
        ("改定について", ["内容を変えることがあります。変更後の内容は、このページに載せた時点から有効です。"]),
    ]
    out = "".join(f'\n<section class="g-sec"><h2 class="g-h2">{E(h)}</h2>{"".join(f"<p>{t}</p>" for t in ps)}</section>' for h, ps in secs)
    return f'<div class="g-wrap g-doc"><h1 class="g-h1">プライバシーポリシー</h1><p class="g-muted g-small">最終更新日：{PRIVACY_DATE}</p>{out}\n</div>'

def build_privacy(site, footer_html):
    rel = os.path.join("privacy", "index.html")
    os.makedirs(os.path.join(site, "privacy"), exist_ok=True)
    with open(os.path.join(site, rel), "w", encoding="utf-8") as f:
        f.write(page("プライバシーポリシー｜TakaTobi", "TakaTobi（takatobi.jp）のプライバシーポリシー。アクセス解析（Googleアナリティクス）とCookie、外部サービスの利用、お問い合わせ先について。",
                     privacy_body(), [("/", "TakaTobi"), (None, "プライバシーポリシー")], footer_html, "privacy/", root="", extras=False))
    return [rel]

# ===== main =====================================================
def write_sitemap(site, written):
    """サイトマップ（sitemap.xml）と robots.txt をサイトの一番上に書く。
    NOINDEX の間はページ側の「検索結果に出さない」指示が優先されるので、置いておいても検索結果には出ない。"""
    urls = [f"{SITE_URL}/"] + [f"{SITE_URL}/" + w.replace(os.sep, "/")[:-len("index.html")]
                               for w in sorted(written) if w.endswith("index.html")]
    xml = ('<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
           + "".join(f"  <url><loc>{E(u)}</loc></url>\n" for u in urls) + "</urlset>\n")
    with open(os.path.join(site, "sitemap.xml"), "w", encoding="utf-8", newline="\n") as f:
        f.write(xml)
    with open(os.path.join(site, "robots.txt"), "w", encoding="utf-8", newline="\n") as f:
        f.write(f"User-agent: *\nAllow: /\n\nSitemap: {SITE_URL}/sitemap.xml\n")

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--site", default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    a = ap.parse_args()
    site = os.path.abspath(a.site)

    data, warnings = build_data(a.xlsx, site)
    os.makedirs(os.path.join(site, "data"), exist_ok=True)
    for k in ("provinces", "spots", "photos", "sources", "regions", "events", "booking"):
        with open(os.path.join(site, "data", f"{k}.json"), "w", encoding="utf-8") as f:
            json.dump(data[k], f, ensure_ascii=False, indent=1)

    if update_top_page(site, data):
        print("トップページ（index.html）の「もうすぐ開催のタイのイベント」を更新")
    # フッターはトップページ（index.html）と同じものを毎回そのまま使う（デザインの二重管理を防ぐ）
    with open(os.path.join(site, "index.html"), encoding="utf-8") as f:
        m = re.search(r"<footer[\s\S]*?</footer>", f.read())
    footer_html = m.group(0)
    written = build_pages(data, site, footer_html) + build_privacy(site, footer_html)
    write_sitemap(site, written)

    print(f"県ページ: {sum(p['has_page'] for p in data['provinces'])} / 都県マスター: {len(data['provinces'])}")
    print(f"スポット: {len(data['spots'])} / 公開写真: {len(data['photos'])}")
    for w in warnings:
        print("  " + w)
    print("生成:", *written, sep="\n  ")

if __name__ == "__main__":
    main()
