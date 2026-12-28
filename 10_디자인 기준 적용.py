# 빌드 (이 폴더에서): pyinstaller --noconfirm --onefile --windowed --name "엑셀PDF생성기_V10" --icon=app.ico --add-data="app.ico;." --add-data="logo.png;." --add-data="NanumGothic.ttf;." --add-data="NanumGothicBold.ttf;." --add-data="fonts;fonts" --hidden-import=openpyxl "10_디자인 기준 적용.py"
# 아이콘을 바꾸려면 make_icon.py 를 고친 뒤 실행 → app.ico
"""
엑셀 → 학생별 PDF 생성기 (Tkinter) — V10

화면 디자인은 같은 폴더의 BRAND.md 기준을 따른다.
  왼쪽: 엑셀 / 저장 / PDF 설정 카드
  오른쪽: 만들 PDF 목록(엑셀을 고르자마자 바로 보임) + 아래 [PDF 생성]
글꼴: fonts 폴더의 Pretendard(OFL)를 프로그램 안에서만 등록해 쓴다. 없으면 맑은 고딕.
PDF 본문 글꼴은 기존과 같이 NanumGothic.
"""

import ctypes
import glob
import os
import platform
import queue
import re
import shutil
import subprocess
import sys
import threading
import tkinter as tk
import tkinter.font
from collections import Counter
from tkinter import filedialog, ttk

import pandas as pd
from PIL import Image, ImageDraw, ImageFont, ImageTk
from reportlab.lib.colors import Color
from reportlab.lib.pagesizes import letter
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

VER = "V10"

# 화면 배율(125%, 150%)에서 글자가 흐릿하지 않도록
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass


# --- 리소스 경로 생성 함수 (exe 변환 시 필수) ---
def resource_path(relative_path):
    """ 실행 파일로 변환되었을 때 임시 폴더 경로를 찾고, 스크립트일 땐 현재 경로를 찾습니다. """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)


LOGO_PATH = resource_path("logo.png")
FONT_DIR = resource_path("fonts")
OUT_NAME = "PDF_output"

try:
    pdfmetrics.registerFont(TTFont("NanumGothic", resource_path("NanumGothic.ttf")))
    pdfmetrics.registerFont(TTFont("NanumGothicBold", resource_path("NanumGothicBold.ttf")))
except Exception:
    pass

PDF_OPTIONS = {"watermark": True}


# ======================= PDF 그리기 =======================
def draw_watermark(c):
    if PDF_OPTIONS["watermark"] and os.path.exists(LOGO_PATH):
        logo = ImageReader(LOGO_PATH)
        c.saveState()
        c.setFillColor(Color(0, 0, 0, alpha=0.05))
        c.setFont("NanumGothic", 12)
        logo_width = logo_height = 400
        x = (letter[0] - logo_width) / 2
        y = (letter[1] - logo_height) / 2
        c.drawImage(logo, x, y, width=logo_width, height=logo_height)
        c.restoreState()


def draw_header_dynamic(c, name, info_text, excel_filename):
    """동적 정보를 표시하는 헤더"""
    header_x, header_y = 100, 720
    c.setFillColor(Color(0.8, 0.9, 1.0, alpha=0.8))
    c.rect(header_x - 10, header_y - 35, 420, 70, fill=1)
    c.setStrokeColor(Color(0.3, 0.5, 0.8, alpha=1))
    c.setLineWidth(2)
    c.rect(header_x - 10, header_y - 35, 420, 70)

    text_y = header_y - 20
    c.setFillColor(Color(0.1, 0.3, 0.6, alpha=1))
    c.setFont("NanumGothicBold", 15)
    c.drawCentredString(header_x + 200, text_y + 25, f"{excel_filename} : {name}")
    if info_text:
        c.setFont("NanumGothic", 13)
        c.drawCentredString(header_x + 200, text_y, info_text)


def draw_multilined_text(c, text, x, y, max_width, is_question=False, is_answer=False,
                         header_func=None, header_args=()):
    """텍스트를 여러 줄로 나누어 출력하고 적절한 간격 조정"""
    words = str(text).split(" ")
    lines, current = [], ""
    for word in words:
        test = current + (" " + word if current else word)
        if pdfmetrics.stringWidth(test, "NanumGothic", 12) < max_width:
            current = test
        else:
            lines.append(current)
            current = word
    lines.append(current)

    line_height = 25 if is_question else 22 if is_answer else 20
    for line in lines:
        if is_question:
            c.setFillColor(Color(0.2, 0.6, 0.2, alpha=1))
            c.setFont("NanumGothicBold", 13)
        elif is_answer:
            c.setFillColor(Color(0.1, 0.1, 0.1, alpha=1))
            c.setFont("NanumGothic", 12)
        else:
            c.setFillColor(Color(0.3, 0.3, 0.3, alpha=1))
            c.setFont("NanumGothic", 12)
        c.drawString(x, y, line)
        y -= line_height
        if y < 80:  # 새 페이지 + 워터마크 + 헤더
            c.showPage()
            draw_watermark(c)
            if header_func and header_args:
                header_func(c, *header_args)
            y = 650

    if is_question:
        y -= 15
    elif is_answer:
        y -= 25
    return y


def write_pdf(path, item, columns, excel_filename):
    """학생 한 명(엑셀 한 줄)의 PDF 를 만든다."""
    row = item["row"]
    info = " ".join(p for p in (
        f"{item['grade']}학년" if item["grade"] is not None else "",
        f"{item['cls']}반" if item["cls"] is not None else "",
        f"{item['num']}번" if item["num"] is not None else "") if p)
    header = (item["name"], info, excel_filename)

    c = canvas.Canvas(path, pagesize=letter)
    draw_watermark(c)
    draw_header_dynamic(c, *header)
    y = 650
    for column in columns:
        if pd.notna(row[column]):
            y = draw_multilined_text(c, f"{column}:", 100, y, 480, is_question=True,
                                     header_func=draw_header_dynamic, header_args=header)
            y = draw_multilined_text(c, str(row[column]), 100, y, 480, is_answer=True,
                                     header_func=draw_header_dynamic, header_args=header)
            if y < 120:
                c.showPage()
                draw_watermark(c)
                draw_header_dynamic(c, *header)
                y = 650
    c.save()


# ======================= 엑셀 → 만들 PDF 목록 =======================
NAME_KEYS = ["이름", "성명", "학생이름", "학생 이름", "원생이름", "원생 이름"]
GRADE_KEYS = ["학년", "학년도"]


def to_int(v):
    try:
        return int(v)
    except (ValueError, TypeError):
        return None


def safe(name):
    return re.sub(r'[\\/:*?"<>|]', "_", name)


def plan_rows(df):
    """엑셀 각 줄을 만들 PDF 로 바꾼다. 이름 열이 없으면 None.
    state: ok(만들 것) / skip(이름 없음) / dup(파일 이름이 겹침) / done / error"""
    name_col = next((k for k in NAME_KEYS if k in df.columns), None)
    if name_col is None:
        return None
    grade_col = next((k for k in GRADE_KEYS if k in df.columns), None)
    has_class, has_number = "반" in df.columns, "번호" in df.columns

    items = []
    for _, row in df.iterrows():
        raw = row[name_col]
        name = "" if pd.isna(raw) else str(raw).strip()
        grade = cls = num = None
        if grade_col and pd.notna(row[grade_col]):
            grade = to_int(row[grade_col])
            if grade is None:
                grade = str(row[grade_col])
        if has_class and pd.notna(row["반"]):
            cls = to_int(row["반"])
        if has_number and pd.notna(row["번호"]):
            num = to_int(row["번호"])

        if grade is not None and cls is not None and num is not None:
            file = f"{grade}학년{cls:02d}반{num:02d}번_{name}.pdf"
        elif cls is not None and num is not None:
            file = f"{cls:02d}반{num:02d}번_{name}.pdf"
        elif grade is not None and cls is None:
            file = f"{grade}학년_{name}.pdf"
        else:
            file = f"{name}.pdf"
        items.append({"row": row, "name": name, "grade": grade, "cls": cls, "num": num,
                      "file": safe(file), "state": "ok" if name else "skip"})

    # 같은 파일 이름이 둘 이상이면(동명이인 등) 서로 덮어쓰므로 만들지 않는다
    counts = Counter(it["file"] for it in items if it["state"] == "ok")
    for it in items:
        if it["state"] == "ok" and counts[it["file"]] > 1:
            it["state"] = "dup"
    return items


def open_path(path):
    try:
        if platform.system() == "Windows":
            os.startfile(path)
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass


# ======================= 화면: 테마 =======================
APP_BG, CARD, LINE, STRIPE, SEG_TRACK = "#F4F5F7", "#FFFFFF", "#E5E7EB", "#FAFBFC", "#ECEEF2"
INK, INK_SOFT, INK_MUTED = "#111827", "#6B7280", "#9CA3AF"
PRIMARY, PRIMARY_HOVER, PRIMARY_PRESS = "#2563EB", "#1D4ED8", "#1E40AF"
PRIMARY_TINT, PRIMARY_INK = "#E8EFFE", "#1E3A8A"
SWITCH_OFF, SWITCH_OFF_HOVER = "#8E95A0", "#737A86"
SUCCESS, WARNING, DANGER, DANGER_HOVER = "#15803D", "#B45309", "#DC2626", "#B91C1C"

ICON_FONT = "Segoe Fluent Icons"
IC_FOLDER, IC_REFRESH, IC_DOC = "\uE8B7", "\uE72C", "\uE8A5"
THEME = None


def load_private_fonts():
    """fonts 폴더의 Pretendard 를 이 프로그램 안에서만 쓰도록 등록 (설치·관리자 권한 불필요)"""
    for path in glob.glob(os.path.join(FONT_DIR, "*.otf")) + glob.glob(os.path.join(FONT_DIR, "*.ttf")):
        try:
            ctypes.windll.gdi32.AddFontResourceExW(path, 0x10, 0)  # FR_PRIVATE
        except Exception:
            pass


class Theme:
    """둥근 부품 이미지를 부드럽게(4배로 그린 뒤 축소) 만들어 ttk 스타일에 입힌다."""

    def __init__(self, root):
        global THEME, ICON_FONT
        self.root = root
        self.S = max(root.winfo_fpixels("1i") / 96, 1.0)
        self.images = []
        load_private_fonts()
        fam = set(tkinter.font.families())
        self.base = "Pretendard" if "Pretendard" in fam else "맑은 고딕"
        self.semi = "Pretendard SemiBold" if "Pretendard SemiBold" in fam else None
        if ICON_FONT not in fam:
            ICON_FONT = "Segoe MDL2 Assets"
        self.style = ttk.Style(root)
        self.build()
        THEME = self

    def px(self, v):
        return max(1, round(v * self.S))

    def font(self, size, weight="normal"):
        if weight == "semibold":
            return (self.semi, size) if self.semi else (self.base, size, "bold")
        return (self.base, size, weight) if weight != "normal" else (self.base, size)

    def rounded(self, w, h, r, fill, outline=None):
        k = 4
        W, H = self.px(w), self.px(h)
        im = Image.new("RGBA", (W * k, H * k), (0, 0, 0, 0))
        ImageDraw.Draw(im).rounded_rectangle(
            [0, 0, W * k - 1, H * k - 1], radius=r * self.S * k, fill=fill,
            outline=outline, width=self.px(1) * k if outline else 0)
        return self._photo(im.resize((W, H), Image.LANCZOS))

    def rounded_px(self, W, H, r, fill, outline=None):
        k = 3
        im = Image.new("RGBA", (W * k, H * k), (0, 0, 0, 0))
        ImageDraw.Draw(im).rounded_rectangle(
            [0, 0, W * k - 1, H * k - 1], radius=self.px(r) * k, fill=fill,
            outline=outline, width=self.px(1) * k if outline else 0)
        return ImageTk.PhotoImage(im.resize((W, H), Image.LANCZOS))

    def glyph(self, ch, size, color):
        """아이콘 글꼴 한 글자를 이미지로 (Tk 가 아이콘 글꼴 획을 뭉개는 것 방지)"""
        win = os.environ.get("WINDIR", r"C:\Windows")
        path = os.path.join(win, "Fonts", "SegoeIcons.ttf")
        if not os.path.exists(path):
            path = os.path.join(win, "Fonts", "segmdl2.ttf")
        k, n = 4, self.px(size)
        font = ImageFont.truetype(path, n * k)
        im = Image.new("RGBA", (n * k, n * k), (0, 0, 0, 0))
        ImageDraw.Draw(im).text((n * k / 2, n * k / 2), ch, font=font, fill=color, anchor="mm")
        return self._photo(im.resize((n, n), Image.LANCZOS))

    def icon_states(self, ch, size=22):
        return (self.glyph(ch, size, INK), "disabled", self.glyph(ch, size, "#C9CDD4"),
                "active", self.glyph(ch, size, PRIMARY))

    def switch(self, on, track):
        k = 4
        W, H = self.px(38), self.px(22)
        im = Image.new("RGBA", (W * k, H * k), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle([0, 0, W * k - 1, H * k - 1], radius=H * k / 2, fill=track)
        m, kd = self.px(3) * k, H * k - 2 * self.px(3) * k
        x = W * k - m - kd if on else m
        d.ellipse([x, m, x + kd, m + kd], fill="#FFFFFF")
        return self._photo(im.resize((W, H), Image.LANCZOS))

    def _photo(self, im):
        ph = ImageTk.PhotoImage(im)
        self.images.append(ph)
        return ph

    def element(self, name, r, states):
        """9칸 늘리기 이미지 요소. 원본은 넉넉히 크게, 요구 크기는 작게(빠르게 그리기)"""
        m = self.px(2 * r + 4)
        self.style.element_create(name, "image", states[0][1], *states[1:], border=self.px(r + 1),
                                  sticky="nsew", width=m, height=m)

    def build(self):
        s, f = self.style, self.font
        s.theme_use("clam")
        s.configure(".", background=APP_BG, foreground=INK, font=f(10), bordercolor=LINE,
                    focuscolor=PRIMARY, troughcolor=LINE, selectbackground=PRIMARY_TINT,
                    selectforeground=INK)
        s.configure("TFrame", background=APP_BG)
        s.configure("Surface.TFrame", background=CARD)
        s.configure("TLabel", background=APP_BG, foreground=INK)
        for surface, bg in (("", APP_BG), ("Card.", CARD)):
            s.configure(f"{surface}Title.TLabel", background=bg, font=f(20, "bold"))
            s.configure(f"{surface}Head.TLabel", background=bg, font=f(12, "semibold"))
            s.configure(f"{surface}Soft.TLabel", background=bg, foreground=INK_SOFT, font=f(9))
            s.configure(f"{surface}Icon.TLabel", background=bg, foreground=PRIMARY, font=(ICON_FONT, 14))
        s.configure("Num.TLabel", background=CARD, font=f(22, "bold"))
        s.configure("NumWarn.TLabel", background=CARD, foreground=WARNING, font=f(22, "bold"))
        s.configure("Name.TLabel", background=CARD, font=f(11, "semibold"))
        s.configure("Big.TLabel", background=CARD, font=f(13, "semibold"))
        s.configure("BigIcon.TLabel", background=CARD, foreground="#C3C8D0", font=(ICON_FONT, 40))
        s.configure("Status.TLabel", background=APP_BG, font=f(11, "semibold"))

        # 버튼: Accent(핵심) / Danger(중지) / Soft(보조) / Ghost(글자만)
        clear = (0, 0, 0, 0)
        btn = {
            "Accent": [("", PRIMARY, None), ("pressed", PRIMARY_PRESS, None), ("active", PRIMARY_HOVER, None),
                       ("disabled", "#AFC3F7", None)],
            "Danger": [("", DANGER, None), ("pressed", "#991B1B", None), ("active", DANGER_HOVER, None),
                       ("disabled", "#F3B4B4", None)],
            "Soft": [("", CARD, "#D5D9E0"), ("pressed", "#E7E9ED", "#C9CED6"), ("active", "#F3F4F6", "#C9CED6"),
                     ("disabled", "#F7F8FA", LINE)],
            "Ghost": [("", clear, None), ("pressed", (17, 24, 39, 30), None), ("active", (17, 24, 39, 16), None),
                      ("disabled", clear, None)],
        }
        for kind, spec in btn.items():
            self.element(f"{kind}.bg", 8, [(st, self.rounded(320, 72, 8, fill, ol)) for st, fill, ol in spec])
            s.layout(f"{kind}.TButton", [(f"{kind}.bg", {"sticky": "nsew", "children": [
                ("Button.padding", {"sticky": "nsew", "children": [
                    ("Button.label", {"sticky": "nsew"})]})]})])
        s.configure("Accent.TButton", foreground="#FFFFFF", font=f(11, "semibold"), padding=(26, 10),
                    anchor="center")
        s.map("Accent.TButton", foreground=[("disabled", "#FFFFFF")])
        s.configure("Danger.TButton", foreground="#FFFFFF", font=f(11, "semibold"), padding=(26, 10),
                    anchor="center")
        s.configure("Soft.TButton", foreground=INK, font=f(11, "semibold"), padding=(16, 9), anchor="center")
        s.map("Soft.TButton", foreground=[("disabled", INK_MUTED)])
        s.configure("Ghost.TButton", foreground=INK_SOFT, font=f(10, "semibold"), padding=(12, 6),
                    anchor="center")
        s.map("Ghost.TButton", foreground=[("disabled", INK_MUTED), ("active", INK)])
        s.configure("ToolIcon.TButton", foreground=INK, padding=(9, 9))
        s.layout("ToolIcon.TButton", s.layout("Ghost.TButton"))
        for kind in ("Accent", "Danger", "Soft", "Ghost", "ToolIcon"):
            for name, bg in ((f"Card.{kind}.TButton", CARD), (f"{kind}.TButton", APP_BG)):
                s.configure(name, background=bg)
                s.map(name, background=[("disabled", bg), ("pressed", bg), ("active", bg)])
        s.configure("Card.Soft.TButton", font=f(12, "semibold"), padding=(16, 10))

        # 스위치 (체크박스 대신)
        s.element_create(
            "Switch.indicator", "image", self.switch(False, SWITCH_OFF),
            ("disabled selected", self.switch(True, "#AFC3F7")), ("disabled", self.switch(False, LINE)),
            ("active selected", self.switch(True, PRIMARY_HOVER)), ("selected", self.switch(True, PRIMARY)),
            ("active", self.switch(False, SWITCH_OFF_HOVER)), sticky="")
        s.layout("Switch.TCheckbutton", [("Checkbutton.padding", {"sticky": "nsew", "children": [
            ("Switch.indicator", {"side": "left", "sticky": ""}),
            ("Checkbutton.label", {"side": "left", "sticky": "w"})]})])
        s.configure("Switch.TCheckbutton", background=CARD, font=f(11), padding=(0, 4), foreground=INK)
        s.map("Switch.TCheckbutton", background=[("active", CARD)], foreground=[("disabled", INK_MUTED)])

        # 세그먼트 (라디오 대신)
        self.element("Seg.bg", 7, [("", self.rounded(240, 56, 7, clear)),
                                   ("selected", self.rounded(240, 56, 7, CARD, "#D9DDE3")),
                                   ("active", self.rounded(240, 56, 7, (17, 24, 39, 12)))])
        s.layout("Seg.TRadiobutton", [("Seg.bg", {"sticky": "nsew", "children": [
            ("Radiobutton.padding", {"sticky": "nsew", "children": [
                ("Radiobutton.label", {"sticky": "nsew"})]})]})])
        s.configure("Seg.TRadiobutton", background=SEG_TRACK, foreground=INK_SOFT, font=f(11, "semibold"),
                    padding=(10, 8), anchor="center")
        s.map("Seg.TRadiobutton", foreground=[("selected", INK), ("active", INK)],
              background=[("active", SEG_TRACK)])

        # 칩 (저장 위치 미리보기)
        self.element("Chip.bg", 6, [("", self.rounded(240, 40, 6, PRIMARY_TINT))])
        self.element("FileChip.bg", 6, [("", self.rounded(240, 40, 6, "#ECEEF2"))])
        for name, el, fg in (("Chip", "Chip.bg", PRIMARY_INK), ("FileChip", "FileChip.bg", INK_SOFT)):
            s.layout(f"{name}.TLabel", [(el, {"sticky": "nsew", "children": [
                ("Label.padding", {"sticky": "nsew", "children": [("Label.label", {"sticky": "nsew"})]})]})])
            s.configure(f"{name}.TLabel", background=APP_BG, foreground=fg, font=f(10, "semibold"),
                        padding=(10, 4))
        s.configure("Sep.TLabel", background=APP_BG, foreground=INK_MUTED, font=f(11))

        # 표
        s.configure("Treeview", background=CARD, fieldbackground=CARD, foreground=INK, borderwidth=0,
                    rowheight=self.px(34), font=f(10))
        s.layout("Treeview", [("Treeview.treearea", {"sticky": "nsew"})])
        s.configure("Treeview.Heading", background=CARD, foreground=INK_SOFT, font=f(10, "semibold"),
                    relief="flat", borderwidth=0, padding=(6, 8))
        s.map("Treeview.Heading", background=[("active", CARD)], foreground=[("active", INK)])
        s.map("Treeview", background=[("selected", PRIMARY_TINT)], foreground=[("selected", INK)])
        s.configure("Card.Vertical.TScrollbar", troughcolor=CARD, background="#D5D9E0", bordercolor=CARD,
                    lightcolor="#D5D9E0", darkcolor="#D5D9E0", arrowcolor=INK_SOFT, gripcount=0,
                    arrowsize=self.px(12))
        s.map("Card.Vertical.TScrollbar", background=[("active", "#BFC4CC")])
        s.configure("Accent.Horizontal.TProgressbar", background=PRIMARY, troughcolor=LINE,
                    bordercolor=LINE, lightcolor=PRIMARY, darkcolor=PRIMARY, thickness=self.px(6))


def style_title_bar(root):
    """제목줄 글자·아이콘은 그리지 않고(작업 표시줄에는 이름 그대로), 색을 앱 바탕과 맞춘다."""
    try:
        root.update_idletasks()
        hwnd = int(root.wm_frame(), 16)

        class WTA_OPTIONS(ctypes.Structure):
            _fields_ = [("dwFlags", ctypes.c_uint32), ("dwMask", ctypes.c_uint32)]
        opt = WTA_OPTIONS(0x1 | 0x2, 0x1 | 0x2)
        ctypes.windll.uxtheme.SetWindowThemeAttribute(hwnd, 1, ctypes.byref(opt), ctypes.sizeof(opt))
        r, g, b = (int(APP_BG[i:i + 2], 16) for i in (1, 3, 5))
        color = ctypes.c_uint32(r | (g << 8) | (b << 16))
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 35, ctypes.byref(color), 4)
    except Exception:
        pass


def make_app_icon():
    """작업 표시줄 아이콘: 파란 둥근 사각형 위 흰 문서(접힌 귀퉁이)"""
    k, n = 4, 64
    im = Image.new("RGBA", (n * k, n * k), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([0, 0, n * k - 1, n * k - 1], radius=14 * k, fill=PRIMARY)
    d.polygon([(18 * k, 12 * k), (38 * k, 12 * k), (47 * k, 21 * k), (47 * k, 52 * k), (18 * k, 52 * k)],
              fill="#FFFFFF")
    d.polygon([(38 * k, 12 * k), (38 * k, 21 * k), (47 * k, 21 * k)], fill="#BFD0FA")
    for y in (29, 36, 43):
        d.rounded_rectangle([23 * k, y * k, (42 if y < 43 else 34) * k, (y + 3) * k], radius=1.5 * k,
                            fill=PRIMARY)
    return ImageTk.PhotoImage(im.resize((n, n), Image.LANCZOS))


class Tooltip:
    """아이콘 버튼에 마우스를 올리면 잠깐 뒤 이름을 보여줌"""

    def __init__(self, widget, text):
        self.widget, self.text, self.tip, self.job = widget, text, None, None
        widget.bind("<Enter>", self._enter, add="+")
        widget.bind("<Leave>", self._leave, add="+")
        widget.bind("<ButtonPress>", self._leave, add="+")

    def _enter(self, _e):
        self.job = self.widget.after(450, self._show)

    def _show(self):
        x = self.widget.winfo_rootx() + self.widget.winfo_width() // 2
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        self.tip = tk.Toplevel(self.widget)
        self.tip.wm_overrideredirect(True)
        self.tip.configure(bg=INK)
        tk.Label(self.tip, text=self.text, bg=INK, fg="#FFFFFF", font=THEME.font(9), padx=8, pady=4).pack()
        self.tip.update_idletasks()
        self.tip.wm_geometry(f"+{x - self.tip.winfo_width() // 2}+{y}")

    def _leave(self, _e):
        if self.job:
            self.widget.after_cancel(self.job)
            self.job = None
        if self.tip:
            self.tip.destroy()
            self.tip = None


# ======================= 화면: 부품 =======================
class RoundBox(tk.Frame):
    """둥근 바탕 이미지를 맨 뒤에 깐 상자 (세그먼트 홈에만 사용)"""

    def __init__(self, parent, fill, outline=None, r=12, bg=APP_BG, pad=18):
        super().__init__(parent, bg=bg, padx=THEME.px(pad), pady=THEME.px(pad), bd=0, highlightthickness=0)
        self._style = (r, fill, outline)
        self._size = None
        self._after = None
        self._bg = tk.Label(self, bd=0, highlightthickness=0, bg=bg)
        p = THEME.px(pad)
        self._bg.place(x=-p, y=-p, relwidth=1, relheight=1, width=2 * p, height=2 * p)
        self._bg.lower()
        self.bind("<Configure>", self._schedule, add="+")

    def _schedule(self, e):
        if e.widget is not self or (e.width, e.height) == self._size:
            return
        self._size = (e.width, e.height)
        if self._after:
            self.after_cancel(self._after)
        self._after = self.after(15, self._redraw)

    def _redraw(self):
        self._after = None
        w, h = self._size
        if w > 2 and h > 2:
            r, fill, outline = self._style
            self._img = THEME.rounded_px(w, h, r, fill, outline)
            self._bg.configure(image=self._img)


class Card(tk.Frame):
    """각진 흰 패널: 흰 바탕 + 1px 옅은 테두리"""

    def __init__(self, parent, pad=16):
        padx, pady = pad if isinstance(pad, tuple) else (pad, pad)
        super().__init__(parent, bg=CARD, padx=THEME.px(padx), pady=THEME.px(pady), bd=0,
                         highlightthickness=1, highlightbackground=LINE, highlightcolor=LINE)


class Segmented(RoundBox):
    """[엑셀 폴더에 | 다른 폴더에] 처럼 하나를 고르는 토글 묶음"""

    def __init__(self, parent, variable, options, command=None):
        super().__init__(parent, SEG_TRACK, None, r=9, bg=CARD, pad=3)
        self.buttons = []
        for i, (value, text) in enumerate(options):
            b = ttk.Radiobutton(self, text=text, value=value, variable=variable, style="Seg.TRadiobutton",
                                command=command, takefocus=True)
            b.grid(row=0, column=i, sticky="nsew")
            self.columnconfigure(i, weight=1, uniform="seg")
            self.buttons.append(b)


class PathTile(ttk.Frame):
    """고른 파일·폴더를 이름 크게 + 경로 작게 보여주고 [변경]. 고르기 전에는 큰 선택 버튼."""

    def __init__(self, parent, variable, on_pick, empty_text, icon=IC_FOLDER):
        super().__init__(parent, style="Surface.TFrame")
        self.var = variable
        self.columnconfigure(1, weight=1)
        self.pick_btn = ttk.Button(self, text=empty_text, style="Card.Soft.TButton", command=on_pick)
        self.icon = ttk.Label(self, text=icon, style="Card.Icon.TLabel")
        self.name = ttk.Label(self, style="Name.TLabel")
        self.path = ttk.Label(self, style="Card.Soft.TLabel")
        self.change = ttk.Button(self, text="변경", style="Card.Ghost.TButton", command=on_pick)
        variable.trace_add("write", lambda *a: self.refresh())
        self.refresh()

    def set_enabled(self, on):
        for b in (self.pick_btn, self.change):
            b.state(["!disabled"] if on else ["disabled"])

    def refresh(self):
        p = self.var.get().strip()
        for w in self.winfo_children():
            w.grid_forget()
        if not p:
            self.pick_btn.grid(row=0, column=0, columnspan=3, sticky="ew")
            return
        name = os.path.basename(p.rstrip("\\/")) or p
        if len(name) > 22:
            name = name[:21] + "…"
        parent = os.path.dirname(p.rstrip("\\/"))
        parts = parent.replace("/", "\\").split("\\")
        short = parent if len(parts) <= 3 else "…\\" + "\\".join(parts[-2:])
        self.icon.grid(row=0, column=0, rowspan=2, sticky="w", padx=(2, 12))
        self.name.configure(text=name)
        self.name.grid(row=0, column=1, sticky="sw")
        self.path.configure(text=short)
        self.path.grid(row=1, column=1, sticky="nw")
        self.change.grid(row=0, column=2, rowspan=2, sticky="e")


class StatTile(Card):
    def __init__(self, parent, label):
        super().__init__(parent, pad=(18, 12))
        self.num = ttk.Label(self, text="–", style="Num.TLabel")
        self.num.pack(anchor="w")
        ttk.Label(self, text=label, style="Card.Soft.TLabel").pack(anchor="w")

    def set(self, value, warn=False):
        self.num.configure(text=str(value), style="NumWarn.TLabel" if warn else "Num.TLabel")


# ======================= 화면: 앱 =======================
class App:
    def __init__(self, root):
        self.root = root
        root.title("엑셀 PDF 생성")
        root.configure(bg=APP_BG)
        self.theme = Theme(root)
        S = self.theme.S
        root.geometry(f"{round(1180 * S)}x{round(780 * S)}")
        root.minsize(round(1040 * S), round(740 * S))

        self.excel = tk.StringVar()
        self.dest_mode = tk.StringVar(value="same")
        self.dest = tk.StringVar()
        self.watermark = tk.BooleanVar(value=os.path.exists(LOGO_PATH))
        self.open_after = tk.BooleanVar(value=True)

        self.df = None
        self.items = []
        self.last_out = ""
        self.worker = None
        self.stop_event = threading.Event()
        self.events = queue.Queue()

        self.build()
        self.load_excel()
        root.after(0, lambda: style_title_bar(root))
        try:  # 창·작업 표시줄 아이콘(파비콘): app.ico, 없으면 같은 모양을 그려서
            root.iconbitmap(default=resource_path("app.ico"))
        except Exception:
            self._icon = make_app_icon()
            root.iconphoto(True, self._icon)
        root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---------- 화면 구성 ----------
    def build(self):
        px = self.theme.px
        outer = ttk.Frame(self.root, padding=(px(22), px(20)))
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(1, weight=1)
        outer.rowconfigure(0, weight=1)

        # ── 왼쪽: 설정
        side = ttk.Frame(outer, width=px(370))
        side.grid(row=0, column=0, sticky="nsw", padx=(0, px(20)))
        side.grid_propagate(False)
        side.columnconfigure(0, weight=1)
        side.rowconfigure(3, weight=1)

        card = Card(side)
        card.grid(row=0, column=0, sticky="ew")
        ttk.Label(card, text="엑셀", style="Card.Head.TLabel").pack(anchor="w", pady=(0, px(8)))
        self.excel_tile = PathTile(card, self.excel, self.pick_excel, "엑셀 선택", icon=IC_DOC)
        self.excel_tile.pack(fill="x")

        card = Card(side)
        card.grid(row=1, column=0, sticky="ew", pady=(px(10), 0))
        ttk.Label(card, text="저장", style="Card.Head.TLabel").pack(anchor="w", pady=(0, px(8)))
        self.dest_seg = Segmented(card, self.dest_mode, [("same", "엑셀 폴더에"), ("other", "다른 폴더에")],
                                  self.on_dest_mode)
        self.dest_seg.pack(fill="x")
        self.dest_tile = PathTile(card, self.dest, self.pick_dest, "저장할 폴더 선택")

        card = Card(side)
        card.grid(row=2, column=0, sticky="ew", pady=(px(10), 0))
        ttk.Label(card, text="PDF", style="Card.Head.TLabel").pack(anchor="w", pady=(0, px(4)))
        self.wm_switch = ttk.Checkbutton(card, text="  로고 워터마크", variable=self.watermark,
                                         style="Switch.TCheckbutton")
        self.wm_switch.pack(anchor="w")
        if not os.path.exists(LOGO_PATH):
            self.wm_switch.state(["disabled"])
        ttk.Checkbutton(card, text="  끝나면 폴더 열기", variable=self.open_after,
                        style="Switch.TCheckbutton").pack(anchor="w")

        ttk.Label(side, text=VER, style="Soft.TLabel").grid(row=4, column=0, sticky="sw")

        # ── 오른쪽: 결과
        main = ttk.Frame(outer)
        main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1)
        main.rowconfigure(3, weight=1)

        top = ttk.Frame(main)
        top.grid(row=0, column=0, sticky="ew")
        ttk.Label(top, text="PDF 생성", style="Title.TLabel").pack(side="left")
        self.refresh_btn = ttk.Button(top, image=self.theme.icon_states(IC_REFRESH), style="ToolIcon.TButton",
                                      command=self.load_excel)
        self.refresh_btn.pack(side="right")
        Tooltip(self.refresh_btn, "엑셀 다시 읽기")

        stats = ttk.Frame(main)
        stats.grid(row=1, column=0, sticky="ew", pady=(px(16), 0))
        self.stat = {}
        for i, (key, label) in enumerate([("all", "전체"), ("todo", "만들 PDF"), ("skip", "이름 없음"),
                                          ("dup", "이름 겹침")]):
            tile = StatTile(stats, label)
            tile.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else px(12), 0))
            stats.columnconfigure(i, weight=1, uniform="stat")
            self.stat[key] = tile

        self.chips = ttk.Frame(main)
        self.chips.grid(row=2, column=0, sticky="ew", pady=(px(16), px(12)))

        lst = Card(main, pad=(14, 8))
        lst.grid(row=3, column=0, sticky="nsew")
        lst.columnconfigure(0, weight=1)
        lst.rowconfigure(0, weight=1)
        cols = ("name", "grade", "cls", "num", "file")
        self.tree = ttk.Treeview(lst, columns=cols, show="headings", selectmode="browse")
        for col, text, width, stretch in [("name", "이름", 140, False), ("grade", "학년", 70, False),
                                          ("cls", "반", 60, False), ("num", "번호", 60, False),
                                          ("file", "파일 이름", 260, True)]:
            self.tree.heading(col, text=text, anchor="w")
            self.tree.column(col, width=px(width), stretch=stretch, anchor="w")
        self.tree.tag_configure("odd", background=STRIPE)
        self.tree.tag_configure("skip", foreground=INK_MUTED)
        self.tree.tag_configure("fail", foreground=DANGER)
        sb = ttk.Scrollbar(lst, orient="vertical", command=self.tree.yview, style="Card.Vertical.TScrollbar")

        def yscroll(first, last):  # 목록이 다 보이면 스크롤바 숨김
            if float(first) <= 0 and float(last) >= 1:
                sb.grid_remove()
            else:
                sb.grid(row=0, column=1, sticky="ns", padx=(px(6), 0))
            sb.set(first, last)
        self.tree.configure(yscrollcommand=yscroll)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Double-1>", self.open_selected)

        self.empty = ttk.Frame(lst, style="Surface.TFrame")
        ttk.Label(self.empty, text=IC_DOC, style="BigIcon.TLabel").pack()
        self.empty_text = ttk.Label(self.empty, style="Big.TLabel", justify="center")
        self.empty_text.pack(pady=(px(10), 0))
        self.empty_btn = ttk.Button(self.empty, text="엑셀 선택", style="Card.Accent.TButton",
                                    command=self.pick_excel)
        self.empty_btn.pack(pady=(px(16), 0))

        bar = ttk.Frame(main)
        bar.grid(row=4, column=0, sticky="ew", pady=(px(16), 0))
        bar.columnconfigure(0, weight=1)
        left = ttk.Frame(bar)
        left.grid(row=0, column=0, sticky="ew", padx=(0, px(20)))
        left.columnconfigure(0, weight=1)
        self.status = ttk.Label(left, style="Status.TLabel")
        self.status.grid(row=0, column=0, sticky="w")
        self.count_label = ttk.Label(left, style="Soft.TLabel")
        self.count_label.grid(row=0, column=1, sticky="e")
        self.progress = ttk.Progressbar(left, mode="determinate", style="Accent.Horizontal.TProgressbar")
        self.open_btn = ttk.Button(bar, text="폴더 열기", style="Soft.TButton",
                                   command=lambda: open_path(self.last_out))
        self.run_btn = ttk.Button(bar, text="PDF 생성", style="Accent.TButton", command=self.run_or_stop)
        self.run_btn.grid(row=0, column=2, sticky="e")

    # ---------- 빈 화면 ----------
    def show_empty(self, text, button="엑셀 선택"):
        self.tree.delete(*self.tree.get_children())
        self.empty_text.configure(text=text)
        self.empty_btn.configure(text=button)
        self.empty.place(relx=0.5, rely=0.5, anchor="center")
        for t in self.stat.values():
            t.set("–")

    # ---------- 설정 ----------
    def pick_excel(self):
        if self.worker:
            return
        cur = self.excel.get().strip()
        path = filedialog.askopenfilename(title="엑셀 파일", filetypes=[("Excel", "*.xlsx *.xls")],
                                          initialdir=os.path.dirname(cur) if cur else None)
        if path:
            self.excel.set(os.path.normpath(path))
            self.load_excel()

    def pick_dest(self):
        if self.worker:
            return
        d = filedialog.askdirectory(title="저장할 폴더", initialdir=self.dest.get() or None)
        if d:
            self.dest.set(os.path.normpath(d))
            self.dest_mode.set("other")
            self.on_dest_mode()

    def on_dest_mode(self):
        if self.dest_mode.get() == "other":
            self.dest_tile.pack(fill="x", pady=(self.theme.px(12), 0))
        else:
            self.dest_tile.pack_forget()
        self.update_chips()
        self.update_idle_status()

    def out_dir(self):
        excel = self.excel.get().strip()
        base = os.path.dirname(excel) if self.dest_mode.get() == "same" else self.dest.get().strip()
        return os.path.join(base, OUT_NAME) if base else ""

    # ---------- 엑셀 읽기 ----------
    def load_excel(self):
        if self.worker:
            return
        self.df, self.items = None, []
        self.open_btn.grid_forget()
        self.count_label.configure(text="")
        path = self.excel.get().strip()
        self.refresh_btn.state(["!disabled"] if path else ["disabled"])
        if not path:
            self.show_empty("엑셀 파일을 선택하세요")
            self.set_status("")
        elif not os.path.isfile(path):
            self.show_empty("파일을 찾을 수 없어요", "다른 파일 선택")
            self.set_status("파일 없음", DANGER)
        else:
            try:
                df = pd.read_excel(path)
                items = plan_rows(df)
            except Exception as e:
                self.show_empty("읽을 수 없는 파일", "다른 파일 선택")
                self.set_status(f"읽기 실패: {str(e)[:60]}", DANGER)
            else:
                if items is None:
                    self.show_empty("이름 열이 없어요", "다른 파일 선택")
                    self.set_status("'이름' 또는 '성명' 열 필요", DANGER)
                else:
                    self.df, self.items = df, items
                    self.empty.place_forget()
                    self.show_items()
                    self.update_idle_status()
        self.update_chips()
        self.update_run()

    def show_items(self):
        self.tree.delete(*self.tree.get_children())
        for i, it in enumerate(self.items):
            self.tree.insert("", "end", iid=str(i), tags=self.tags(i), values=(
                it["name"] or "–", "" if it["grade"] is None else it["grade"],
                "" if it["cls"] is None else it["cls"], "" if it["num"] is None else it["num"],
                it["file"] if it["name"] else "이름 없음"))
        self.update_stats()

    def tags(self, i):
        state = self.items[i]["state"]
        t = ["odd"] if i % 2 else []
        if state == "skip":
            t.append("skip")
        elif state in ("dup", "error"):
            t.append("fail")
        return t

    def update_stats(self):
        c = Counter(it["state"] for it in self.items)
        self.stat["all"].set(len(self.items))
        self.stat["todo"].set(c["ok"] + c["done"] + c["error"])
        self.stat["skip"].set(c["skip"], warn=c["skip"] > 0)
        self.stat["dup"].set(c["dup"], warn=c["dup"] > 0)

    def update_chips(self):
        for w in self.chips.winfo_children():
            w.destroy()
        out = self.out_dir()
        sample = next((it["file"] for it in self.items if it["state"] != "skip"), None)
        if not sample or not out:
            if self.items and not out:
                ttk.Label(self.chips, text="저장할 폴더를 선택하세요", style="Soft.TLabel").pack(side="left")
            return
        parent = os.path.dirname(out)
        for text in (os.path.basename(parent) or parent, OUT_NAME):
            ttk.Label(self.chips, text=text, style="Chip.TLabel").pack(side="left")
            ttk.Label(self.chips, text="›", style="Sep.TLabel").pack(side="left", padx=self.theme.px(6))
        ttk.Label(self.chips, text=sample, style="FileChip.TLabel").pack(side="left")

    def todo(self):
        return [i for i, it in enumerate(self.items) if it["state"] in ("ok", "done", "error")]

    def update_idle_status(self):
        if self.worker or not self.items:
            return
        dup = sum(it["state"] == "dup" for it in self.items)
        n = len(self.todo())
        if dup:
            self.set_status(f"이름 겹침 {dup}개 · 학년·반·번호 필요", DANGER)
        elif not self.out_dir():
            self.set_status("저장할 폴더 선택", WARNING)
        elif n:
            self.set_status(f"{n}개 생성 예정")
        else:
            self.set_status("만들 PDF 없음", INK_SOFT)
        self.update_run()

    def update_run(self):
        if self.worker:
            return
        ok = bool(self.todo()) and not any(it["state"] == "dup" for it in self.items) and bool(self.out_dir())
        self.run_btn.state(["!disabled"] if ok else ["disabled"])

    def set_status(self, text, color=INK, count=""):
        self.status.configure(text=text, foreground=color)
        self.count_label.configure(text=count)

    # ---------- 작업 ----------
    def set_busy(self, busy):
        state = ["disabled"] if busy else ["!disabled"]
        self.refresh_btn.state(state)
        self.excel_tile.set_enabled(not busy)
        self.dest_tile.set_enabled(not busy)
        for b in self.dest_seg.buttons:
            b.state(state)
        if busy:
            self.run_btn.configure(text="중지", style="Danger.TButton")
            self.run_btn.state(["!disabled"])
            self.open_btn.grid_forget()
            self.progress.configure(value=0)
            self.progress.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(self.theme.px(8), 0))
        else:
            self.run_btn.configure(text="PDF 생성", style="Accent.TButton")
            self.progress.grid_forget()

    def run_or_stop(self):
        if self.worker:
            self.stop_event.set()
            self.run_btn.state(["disabled"])
            return
        out = self.out_dir()
        if not os.path.isdir(os.path.dirname(out)):
            self.set_status("저장 폴더 없음", DANGER)
            return
        for i in self.todo():
            self.items[i]["state"] = "ok"
        self.show_items()
        todo = [(i, self.items[i]) for i in self.todo()]
        PDF_OPTIONS["watermark"] = self.watermark.get()
        title = os.path.splitext(os.path.basename(self.excel.get()))[0]
        self.last_out = out
        self.stop_event.clear()
        self.worker = threading.Thread(target=self.generate, args=(out, todo, list(self.df.columns), title),
                                       daemon=True)
        self.set_busy(True)
        self.set_status("PDF 만드는 중", INK_SOFT, f"0/{len(todo)}")
        self.worker.start()
        self.root.after(100, self.poll)

    def generate(self, out, todo, columns, title):
        """작업 스레드: 화면은 건드리지 않고 events 로만 알린다."""
        put = self.events.put
        try:
            if os.path.exists(out):
                shutil.rmtree(out)
            os.makedirs(out)
        except PermissionError:
            put(("fail", f"{OUT_NAME} 폴더가 사용 중이에요 · 닫고 다시"))
            return
        except Exception as e:
            put(("fail", f"폴더 준비 실패: {str(e)[:60]}"))
            return
        made = failed = 0
        for n, (i, it) in enumerate(todo, 1):
            if self.stop_event.is_set():
                break
            try:
                write_pdf(os.path.join(out, it["file"]), it, columns, title)
                made += 1
                put(("row", i, "done"))
            except Exception:
                failed += 1
                put(("row", i, "error"))
            put(("progress", n, len(todo)))
        put(("end", made, failed, self.stop_event.is_set()))

    def poll(self):
        try:
            while True:
                ev = self.events.get_nowait()
                kind = ev[0]
                if kind == "row":
                    _, i, state = ev
                    self.items[i]["state"] = state
                    self.tree.item(str(i), tags=self.tags(i))
                elif kind == "progress":
                    _, n, total = ev
                    self.progress.configure(value=n / total * 100)
                    self.count_label.configure(text=f"{n}/{total}")
                elif kind == "fail":
                    self.finish()
                    self.set_status(ev[1], DANGER)
                elif kind == "end":
                    _, made, failed, stopped = ev
                    self.finish()
                    if stopped:
                        self.set_status(f"{made}개 생성 후 중지", WARNING)
                    elif failed:
                        self.set_status(f"{made}개 생성 · {failed}개 실패", WARNING)
                    else:
                        self.set_status(f"{made}개 생성 완료", SUCCESS)
                    if made:
                        self.open_btn.grid(row=0, column=1, sticky="e", padx=(0, self.theme.px(10)))
                        if self.open_after.get() and not stopped:
                            open_path(self.last_out)
        except queue.Empty:
            pass
        if self.worker is not None:
            self.root.after(100, self.poll)

    def finish(self):
        self.worker = None
        self.set_busy(False)
        self.update_stats()
        self.update_run()

    def open_selected(self, _e=None):
        sel = self.tree.selection()
        if sel and self.last_out:
            it = self.items[int(sel[0])]
            path = os.path.join(self.last_out, it["file"])
            if it["state"] == "done" and os.path.isfile(path):
                open_path(path)

    def on_close(self):
        self.stop_event.set()
        self.root.destroy()


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
