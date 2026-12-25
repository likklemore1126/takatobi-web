"""写真の軽い版（WebP）を作る。元の写真（images/ の jpg・png）は変えない。

使い方： python3 tools/make_small_photos.py      （サイトのフォルダで実行）
- images/spots/<ID>.jpg → images/small/<ID>-480.webp・-960.webp・-1280.webp
- トップページなどの写真・アイコン → images/small/<名前>.webp
すでにあるものは作り直さない（元の写真のほうが新しい時だけ作り直す）。
"""
import glob, os
from PIL import Image, ImageOps

SITE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(SITE, "images", "small")
WIDTHS = (480, 960, 1280)
# トップページ・共通部分の画像：(名前, 最大の幅, 画質)
TOP = [("hero-watpaknam.jpg", 1200, 74), ("brand-logo.png", 120, 85), ("app-yubisashi.png", 210, 85),
       ("app-thai-pocket-cards.png", 210, 85), ("app-romantic-yubisashi.png", 210, 85), ("book-junbicho.jpg", 400, 80),
       ("profile-tak-tiger.jpg", 480, 78), ("memo-chiangmai-tigerzoo.png", 480, 80)] + \
      [(os.path.basename(f), 700, 76) for f in sorted(glob.glob(os.path.join(SITE, "images", "photo-*.jpg")))]

def save(src, dst, width, q):
    if os.path.exists(dst) and os.path.getmtime(dst) >= os.path.getmtime(src):
        return 0
    im = ImageOps.exif_transpose(Image.open(src))
    im = im.convert("RGBA" if im.mode in ("RGBA", "LA", "P") else "RGB")
    if im.width > width:
        im = im.resize((width, round(im.height * width / im.width)), Image.LANCZOS)
    im.save(dst, "WEBP", quality=q, method=5)
    return 1

def main():
    os.makedirs(OUT, exist_ok=True)
    n = 0
    for f in sorted(glob.glob(os.path.join(SITE, "images", "spots", "*.jpg"))):
        name = os.path.splitext(os.path.basename(f))[0]
        w0 = Image.open(f).width
        for w in WIDTHS:
            if w <= w0:
                n += save(f, os.path.join(OUT, f"{name}-{w}.webp"), w, 76)
    for name, w, q in TOP:
        n += save(os.path.join(SITE, "images", name), os.path.join(OUT, os.path.splitext(name)[0] + ".webp"), w, q)
    print(f"軽い写真を作成: {n}枚")

if __name__ == "__main__":
    main()
