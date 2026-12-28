"""app.ico 만들기: 파란 둥근 사각형(BRAND.md PRIMARY) 위 흰 문서 + 파란 글줄.
실행: python make_icon.py  →  같은 폴더에 app.ico (16~256px 묶음), app.png(256px)"""

import os

from PIL import Image, ImageDraw

PRIMARY, FOLD = "#2563EB", "#BFD0FA"
HERE = os.path.dirname(os.path.abspath(__file__))


def draw(n, k=4):
    """64 단위 좌표로 그린 뒤 n 픽셀로 줄인다 (4배로 그려 가장자리를 부드럽게)."""
    N = n * k
    u = N / 64
    im = Image.new("RGBA", (N, N), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([0, 0, N - 1, N - 1], radius=14 * u, fill=PRIMARY)
    d.polygon([(18 * u, 11 * u), (37 * u, 11 * u), (47 * u, 21 * u), (47 * u, 53 * u), (18 * u, 53 * u)],
              fill="#FFFFFF")
    d.polygon([(37 * u, 11 * u), (37 * u, 21 * u), (47 * u, 21 * u)], fill=FOLD)
    lines = ((29, 42), (36, 42), (43, 35)) if n >= 24 else ((31, 42), (40, 36))  # 작으면 줄을 줄임
    for y, x2 in lines:
        d.rounded_rectangle([23 * u, y * u, x2 * u, (y + 3.2) * u], radius=1.6 * u, fill=PRIMARY)
    return im.resize((n, n), Image.LANCZOS)


if __name__ == "__main__":
    sizes = [16, 20, 24, 32, 40, 48, 64, 128, 256]
    big = draw(256)
    big.save(os.path.join(HERE, "app.png"))
    big.save(os.path.join(HERE, "app.ico"), sizes=[(s, s) for s in sizes],
             append_images=[draw(s) for s in sizes[:-1]])
    print("app.ico, app.png 생성")
