# 빌드 (이 폴더에서): pyinstaller --noconfirm --onefile --windowed --name "Xlsx2Pdf_V11" --icon=app.ico --add-data="app.ico;." --add-data="logo.png;." --add-data="NanumGothic.ttf;." --add-data="NanumGothicBold.ttf;." --add-data="fonts;fonts" --hidden-import=openpyxl "11_.py"
#   logo.png 가 없으면 --add-data="logo.png;." 를 빼고 빌드 (exe 옆에 logo.png 를 두어도 워터마크로 쓴다)
# 아이콘을 바꾸려면 make_icon.py 를 고친 뒤 실행 → app.ico
"""
Xlsx2Pdf report generator (엑셀2PDF 보고서 생성기) — V11
엑셀 한 줄 = 학생 한 명의 PDF 보고서 (Tkinter)
  V11: 워터마크에 기본 로고 대신 내 그림(기본 로고만큼 옅게 맞춤)을 쓸 수 있고,
       학생별 PDF 대신 학번 순서로 이어 붙인 PDF 한 개로도 만들 수 있다.

화면 디자인은 같은 폴더의 BRAND.md 기준을 따른다.
  왼쪽: 엑셀 / 저장 / PDF 설정 카드
  오른쪽: 만들 PDF 목록(엑셀을 고르자마자 바로 보임) + 아래 [PDF 생성]
글꼴: fonts 폴더의 Pretendard(OFL)를 프로그램 안에서만 등록해 쓴다. 없으면 맑은 고딕.
PDF 본문 글꼴은 기존과 같이 NanumGothic.
"""

import ctypes
import datetime
import glob
import io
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

import numpy as np
import pandas as pd
from PIL import Image, ImageDraw, ImageFont, ImageOps, ImageTk
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

APP_NAME = "Xlsx2Pdf report generator"
APP_NAME_KO = "엑셀2PDF 보고서 생성기"
VER = "V11"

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


def app_dir():
    """exe 또는 스크립트가 있는 폴더"""
    return os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))


# 워터마크 로고: 프로그램 옆의 logo.png 를 먼저, 없으면 exe 안에 넣어 둔 것
LOGO_PATH = next((p for p in (os.path.join(app_dir(), "logo.png"), resource_path("logo.png"))
                  if os.path.exists(p)), resource_path("logo.png"))
FONT_DIR = resource_path("fonts")
OUT_NAME = "PDF_output"

try:
    pdfmetrics.registerFont(TTFont("NanumGothic", resource_path("NanumGothic.ttf")))
    pdfmetrics.registerFont(TTFont("NanumGothicBold", resource_path("NanumGothicBold.ttf")))
except Exception:
    pass


# ======================= PDF 그리기 =======================
# A4, 흰 바탕. 상자 대신 글자 크기·굵기·여백으로 구역을 나눈다.
#   1쪽 머리: 문서 제목(작게, 파랑) / 이름(크게) / 학번·학년·반·번호(회색) / 가는 선
#   2쪽부터: 위쪽에 '이름 · 학년 반 번호 … 문서 제목' 한 줄
#   항목: 열 제목(작게, 파랑, 굵게) → 내용(11pt, 줄 간격 넉넉히) → 항목 사이 가는 선
#   모든 쪽 아래 가운데: 쪽수 "1 / 5"
PAGE_W, PAGE_H = A4
MARGIN_X = 58
CONTENT_W = PAGE_W - 2 * MARGIN_X
BODY_TOP_FIRST = PAGE_H - 160      # 1쪽 내용 시작 (머리 아래)
BODY_TOP = PAGE_H - 92             # 2쪽부터 내용 시작
BODY_BOTTOM = 70                   # 이 아래로는 내용을 쓰지 않음 (쪽수 자리)

F_REG, F_BOLD = "NanumGothic", "NanumGothicBold"
P_INK, P_SOFT, P_MUTED = HexColor("#111827"), HexColor("#6B7280"), HexColor("#9CA3AF")
P_LINE, P_RULE, P_ACCENT = HexColor("#E5E7EB"), HexColor("#D1D5DB"), HexColor("#2563EB")

LABEL_SIZE, BODY_SIZE = 9.5, 11
BODY_LEADING = 19                  # 11pt 글자에 1.7배 줄 간격
LABEL_GAP = 17                     # 열 제목 → 내용 첫 줄
ITEM_GAP = 40                      # 긴 항목 뒤: 마지막 줄 → 다음 제목 (가운데에 구분선)
SHORT_GAP = 30                     # 짧은 항목('제목 | 값' 한 줄) 사이
KEY_W = 128                        # 짧은 항목의 제목 칸 너비

PDF_OPTIONS = {"watermark": None}   # prepare_watermark() 결과, None 이면 워터마크 없음

WM_WIDTH, WM_MAX_H = 300, 360      # 워터마크 크기: 너비 300pt, 세로로 긴 그림은 높이 360pt 까지
WM_ALPHA = 0.04                    # 기본 로고의 투명도
WM_ALPHA_RANGE = (0.008, 0.08)     # 내 그림에 맞춘 투명도의 아래·위 한계
REF_INK = (0.19, 0.74)             # logo.png 가 없을 때 쓰는 기본 로고의 진하기 (평균, 가장 진한 1%)


def text_width(text, font, size):
    return pdfmetrics.stringWidth(text, font, size)


def wrap_text(text, font, size, width):
    """줄 바꿈: 칸 안의 줄바꿈은 그대로, 긴 줄은 어절(띄어쓰기) 단위로,
    한 어절이 한 줄보다 길면(URL·띄어쓰기 없는 문장) 글자 단위로 자른다."""
    lines = []
    for para in str(text).replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        para = para.rstrip()
        if not para:
            lines.append("")
            continue
        cur = ""
        for word in para.split(" "):
            cand = word if not cur else f"{cur} {word}"
            if text_width(cand, font, size) <= width:
                cur = cand
                continue
            if cur:
                lines.append(cur)
            while text_width(word, font, size) > width:
                n = 1
                while n < len(word) and text_width(word[:n + 1], font, size) <= width:
                    n += 1
                lines.append(word[:n])
                word = word[n:]
            cur = word
        lines.append(cur)
    while lines and not lines[-1]:
        lines.pop()
    return lines or [""]


def format_value(v):
    """엑셀 값을 읽기 좋게: 3.0 → 3, 날짜 → 2026-03-02"""
    if isinstance(v, bool):
        return "예" if v else "아니오"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, (pd.Timestamp, datetime.datetime)):
        return v.strftime("%Y-%m-%d") if (v.hour, v.minute, v.second) == (0, 0, 0) else v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


class ReportCanvas(canvas.Canvas):
    """쪽을 모아 두었다가 저장할 때 전체 쪽수를 알고 쪽마다 머리·쪽수를 그린다.
    한 파일에 여러 학생을 넣으면 쪽마다 주인(StudentReport)을 기억해 두고,
    쪽수는 학생마다 '1 / 3' 처럼 따로 센다. bookmarks=True 면 학생마다 책갈피를 단다."""

    def __init__(self, *args, bookmarks=False, **kwargs):
        super().__init__(*args, **kwargs)
        self._pages, self.owner, self.bookmarks = [], None, bookmarks

    def showPage(self):
        self._pages.append((dict(self.__dict__), self.owner))
        self._startPage()

    def drop_pages_from(self, n):
        """n 번째 쪽부터 버린다 (한 학생을 그리다 실패했을 때 반쯤 그린 쪽 지우기)"""
        del self._pages[n:]
        self._startPage()

    def save(self):
        pages = self._pages
        totals = Counter(owner for _, owner in pages)
        seen = Counter()
        for state, owner in pages:
            self.__dict__.update(state)
            seen[owner] += 1
            owner.decorate(self, seen[owner], totals[owner])
            super().showPage()
        super().save()


def new_canvas(path, title, subject, bookmarks=False):
    c = ReportCanvas(path, pagesize=A4, pageCompression=1, bookmarks=bookmarks)
    c.setTitle(title)
    c.setSubject(subject)
    c.setCreator(f"{APP_NAME} {VER}")
    return c


def ink_stats(im):
    """그림이 종이를 얼마나 어둡게 덮는지: (평균, 가장 진한 1%). 0 = 흰색·투명, 1 = 검정·불투명"""
    small = im.convert("RGBA")
    small.thumbnail((256, 256))
    a = np.asarray(small, dtype=np.float32) / 255
    ink = (1 - (a[..., 0] * 0.299 + a[..., 1] * 0.587 + a[..., 2] * 0.114)) * a[..., 3]
    return float(ink.mean()), float(np.percentile(ink, 99))


def load_picture(path):
    """그림 파일을 RGBA 로 연다. 휴대폰 사진의 회전 정보를 반영하고, 큰 사진은 줄인다(PDF 용량)."""
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im).convert("RGBA")
    im.thumbnail((1600, 1600))
    return im


def prepare_watermark(path, custom):
    """워터마크를 한 번 준비해 둔다. 기본 로고는 지금처럼 투명도 0.04.
    내 그림은 기본 로고와 같은 진하기로 보이도록 투명도를 맞춘다:
    평균 진하기(얼마나 넓게 덮는지)와 가장 진한 부분 둘 다 기본 로고를 넘지 않게 한다.
    그래서 어둡고 꽉 찬 사진은 더 옅게, 가는 선 그림은 조금 덜 옅게 깔린다."""
    if custom:
        im = load_picture(path)
        mean, peak = ink_stats(im)
        try:
            ref_mean, ref_peak = ink_stats(load_picture(LOGO_PATH))
        except Exception:
            ref_mean, ref_peak = REF_INK
        alpha = WM_ALPHA * min(ref_mean / max(mean, 1e-4), ref_peak / max(peak, 1e-4))
        alpha = min(max(alpha, WM_ALPHA_RANGE[0]), WM_ALPHA_RANGE[1])
        buf = io.BytesIO()
        if im.getextrema()[3][0] == 255:  # 투명한 곳이 없는 사진은 JPEG 로 (PDF 용량)
            im.convert("RGB").save(buf, "JPEG", quality=85)
        else:
            im.save(buf, "PNG")
        buf.seek(0)
        image = ImageReader(buf)
    else:
        image, alpha = ImageReader(path), WM_ALPHA
    iw, ih = image.getSize()
    w, h = WM_WIDTH, WM_WIDTH * ih / iw
    if h > WM_MAX_H:
        w, h = WM_MAX_H * iw / ih, WM_MAX_H
    return {"image": image, "w": w, "h": h, "alpha": alpha}


def draw_watermark(c):
    """가운데 로고를 아주 옅게 (내용 뒤에 깔리도록 쪽을 시작할 때 그림)"""
    wm = PDF_OPTIONS["watermark"]
    if not wm:
        return
    c.saveState()
    c.setFillAlpha(wm["alpha"])
    c.drawImage(wm["image"], (PAGE_W - wm["w"]) / 2, (PAGE_H - wm["h"]) / 2 - 20,
                width=wm["w"], height=wm["h"], mask="auto")
    c.restoreState()


class StudentReport:
    """학생 한 명의 PDF"""

    def __init__(self, c, doc_title, name, info, fields, outline=""):
        self.doc_title, self.name, self.info, self.fields = doc_title, name, info, fields
        self.outline = outline or name     # 한 파일로 합칠 때 책갈피 이름
        self.c = c
        self.page = 0
        self.y = 0
        self.gap = ITEM_GAP

    # ---- 쪽 ----
    def new_page(self):
        if self.page:
            self.c.showPage()
        self.page += 1
        draw_watermark(self.c)
        if self.page == 1:
            self.draw_title_block()
            self.y = BODY_TOP_FIRST
        else:
            self.y = BODY_TOP

    def draw_title_block(self):
        c, top = self.c, PAGE_H - 62
        c.setFillColor(P_ACCENT)
        c.setFont(F_BOLD, 9.5)
        c.drawString(MARGIN_X, top, self.fit(self.doc_title, F_BOLD, 9.5, CONTENT_W))
        c.setFillColor(P_INK)
        c.setFont(F_BOLD, 24)
        c.drawString(MARGIN_X, top - 34, self.fit(self.name, F_BOLD, 24, CONTENT_W))
        if self.info:
            c.setFillColor(P_SOFT)
            c.setFont(F_REG, 11)
            c.drawString(MARGIN_X, top - 56, self.info)
        c.setStrokeColor(P_INK)
        c.setLineWidth(1.2)
        c.line(MARGIN_X, top - 74, PAGE_W - MARGIN_X, top - 74)

    def decorate(self, c, page, total):
        """저장할 때 쪽마다: 2쪽부터 위쪽 한 줄 머리, 모든 쪽 아래 쪽수"""
        if page == 1 and c.bookmarks:  # 합친 파일: 학생 첫 쪽에 책갈피
            key = f"student{id(self)}"
            c.bookmarkPage(key)
            c.addOutlineEntry(self.outline, key, level=0)
        c.saveState()
        if page > 1:
            y = PAGE_H - 50
            c.setFont(F_BOLD, 9)
            c.setFillColor(P_INK)
            c.drawString(MARGIN_X, y, self.name)
            if self.info:
                c.setFont(F_REG, 9)
                c.setFillColor(P_SOFT)
                c.drawString(MARGIN_X + text_width(self.name, F_BOLD, 9) + 10, y, self.info)
            c.setFont(F_REG, 9)
            c.setFillColor(P_MUTED)
            c.drawRightString(PAGE_W - MARGIN_X, y, self.fit(self.doc_title, F_REG, 9, CONTENT_W / 2))
            c.setStrokeColor(P_LINE)
            c.setLineWidth(0.6)
            c.line(MARGIN_X, y - 10, PAGE_W - MARGIN_X, y - 10)
        c.setFont(F_REG, 9)
        c.setFillColor(P_SOFT)
        c.drawCentredString(PAGE_W / 2, 36, f"{page} / {total}")
        c.restoreState()

    @staticmethod
    def fit(text, font, size, width):
        if text_width(text, font, size) <= width:
            return text
        while text and text_width(text + "…", font, size) > width:
            text = text[:-1]
        return text + "…"

    # ---- 내용 ----
    def draw_label(self, label, cont=False):
        c = self.c
        c.setFont(F_BOLD, LABEL_SIZE)
        c.setFillColor(P_ACCENT)
        label = self.fit(label, F_BOLD, LABEL_SIZE, CONTENT_W - 60)
        c.drawString(MARGIN_X, self.y, label)
        if cont:
            c.setFont(F_REG, LABEL_SIZE)
            c.setFillColor(P_MUTED)
            c.drawString(MARGIN_X + text_width(label, F_BOLD, LABEL_SIZE) + 6, self.y, "(이어서)")
        self.y -= LABEL_GAP

    def draw_field(self, label, value, first):
        """짧은 항목(한 줄)은 '제목 | 값' 한 줄로, 긴 항목은 제목 아래에 내용을 쓴다."""
        c = self.c
        short = ("\n" not in value and text_width(value, F_REG, BODY_SIZE) <= CONTENT_W - KEY_W
                 and text_width(label, F_BOLD, LABEL_SIZE) <= KEY_W - 14)
        lines = None if short else wrap_text(value, F_REG, BODY_SIZE, CONTENT_W)
        # 쪽 끝에 제목만 외롭게 남지 않도록: 제목 + 내용 두 줄이 안 들어가면 다음 쪽
        need = BODY_LEADING if short else LABEL_GAP + BODY_LEADING * min(len(lines), 2)
        if self.y - need < BODY_BOTTOM:
            self.new_page()
        elif not first:  # 항목 사이 구분선: 앞 글자 아래와 이 제목 위의 한가운데
            mid = self.y + self.gap / 2 + 2.5
            c.setStrokeColor(P_LINE)
            c.setLineWidth(0.6)
            c.line(MARGIN_X, mid, PAGE_W - MARGIN_X, mid)

        if short:
            c.setFont(F_BOLD, LABEL_SIZE)
            c.setFillColor(P_ACCENT)
            c.drawString(MARGIN_X, self.y + 0.5, label)
            c.setFont(F_REG, BODY_SIZE)
            c.setFillColor(P_INK)
            c.drawString(MARGIN_X + KEY_W, self.y, value)
            self.gap = SHORT_GAP
            self.y -= self.gap
            return

        self.draw_label(label)
        for line in lines:
            if self.y < BODY_BOTTOM:
                self.new_page()
                self.draw_label(label, cont=True)
            if line:
                c.setFont(F_REG, BODY_SIZE)
                c.setFillColor(P_INK)
                c.drawString(MARGIN_X, self.y, line)
                self.y -= BODY_LEADING
            else:  # 빈 줄(문단 사이)은 줄 간격의 60%만
                self.y -= BODY_LEADING * 0.6
        self.gap = ITEM_GAP
        self.y += BODY_LEADING - self.gap

    def build(self):
        """캔버스에 이 학생의 쪽들을 그린다 (저장은 부른 쪽에서)"""
        self.c.owner = self
        self.new_page()
        for i, (label, value) in enumerate(self.fields):
            self.draw_field(label, value, first=(i == 0))
        self.c.showPage()


def add_student(c, item, columns, excel_filename):
    """캔버스에 학생 한 명(엑셀 한 줄)을 그린다. 이름·학번·학년·반·번호는 머리에 있으므로 본문에서 뺀다."""
    row, hide = item["row"], item["hide"]
    place = " ".join(p for p in (
        f"{item['grade']}학년" if item["grade"] is not None else "",
        f"{item['cls']}반" if item["cls"] is not None else "",
        f"{item['num']}번" if item["num"] is not None else "") if p)
    info = "   ·   ".join(p for p in (f"학번 {item['sid']}" if item["sid"] else "", place) if p)
    fields = []
    for column in columns:
        if column in hide or pd.isna(row[column]):
            continue
        value = format_value(row[column])
        if value:
            fields.append((str(column), value))
    outline = " ".join(p for p in (item["sid"] or place, item["name"]) if p)
    StudentReport(c, excel_filename, item["name"], info, fields, outline).build()


def write_pdf(path, item, columns, excel_filename):
    """학생 한 명의 PDF 파일"""
    c = new_canvas(path, f"{excel_filename} - {item['name']}", excel_filename)
    add_student(c, item, columns, excel_filename)
    c.save()


def combined_name(excel_filename):
    return safe(f"{excel_filename}_전체.pdf")


def student_order(index, item):
    """한 파일로 합칠 때의 순서: 학년·반·번호(=학번) → 반·번호 → 나눌 수 없는 학번 → 엑셀 순서"""
    g, c, n, sid = item["grade"], item["cls"], item["num"], item["sid"]
    if all(isinstance(v, int) for v in (g, c, n)):
        return (0, g, c, n, "", index)
    if isinstance(c, int) and isinstance(n, int):
        return (1, 0, c, n, "", index)
    if sid:
        return (2, 0, 0, 0, sid.zfill(20), index)
    return (3, 0, 0, 0, "", index)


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


STUDENT_ID_KEYS = ["학번"]


def id_text(v):
    """학번 칸 값을 글자로: 10101.0 → '10101', ' 10101 ' → '10101', 빈칸 → ''"""
    if pd.isna(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def split_student_id(text):
    """학번을 (학년, 반, 번호)로 나눈다. 못 나누면 None.
    5자리 10101 → 1학년 01반 01번 / 4자리 1101 → 1학년 1반 01번 (반이 한 자리인 학교)"""
    if not text.isdigit():
        return None
    if len(text) == 5:
        g, c, n = int(text[0]), int(text[1:3]), int(text[3:])
    elif len(text) == 4:
        g, c, n = int(text[0]), int(text[1]), int(text[2:])
    else:
        return None
    return (g, c, n) if g and c and n else None


def plan_rows(df):
    """엑셀 각 줄을 만들 PDF 로 바꾼다. 이름 열이 없으면 None.
    state: ok(만들 것) / skip(이름 없음) / dup(파일 이름이 겹침) / done / error"""
    name_col = next((k for k in NAME_KEYS if k in df.columns), None)
    if name_col is None:
        return None
    grade_col = next((k for k in GRADE_KEYS if k in df.columns), None)
    has_class, has_number = "반" in df.columns, "번호" in df.columns
    id_col = next((k for k in STUDENT_ID_KEYS if k in df.columns), None)
    # PDF 머리에 이미 나오는 열은 본문에서 뺀다
    hide = {c for c in (name_col, grade_col, id_col, "반" if has_class else None,
                        "번호" if has_number else None) if c}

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

        # 학년·반·번호 열이 없거나 비어 있으면 학번에서 채운다 (열에 값이 있으면 그 값이 먼저)
        sid = id_text(row[id_col]) if id_col else ""
        parts = split_student_id(sid) if sid else None
        if parts:
            grade = parts[0] if grade is None else grade
            cls = parts[1] if cls is None else cls
            num = parts[2] if num is None else num

        if grade is not None and cls is not None and num is not None:
            file = f"{grade}학년{cls:02d}반{num:02d}번_{name}.pdf"
        elif cls is not None and num is not None:
            file = f"{cls:02d}반{num:02d}번_{name}.pdf"
        elif sid:  # 나눌 수 없는 학번(예: 2024001)은 그대로 앞에 붙여 동명이인을 구분
            file = f"{sid}_{name}.pdf"
        elif grade is not None and cls is None:
            file = f"{grade}학년_{name}.pdf"
        else:
            file = f"{name}.pdf"
        items.append({"row": row, "name": name, "grade": grade, "cls": cls, "num": num, "sid": sid,
                      "hide": hide, "file": safe(file), "state": "ok" if name else "skip", "dup": False})

    # 같은 파일 이름이 둘 이상이면(동명이인 등) 서로 덮어쓰므로 만들지 않는다
    counts = Counter(it["file"] for it in items if it["state"] == "ok")
    for it in items:
        if it["state"] == "ok" and counts[it["file"]] > 1:
            it["state"], it["dup"] = "dup", True
    return items


class ReadProblem(Exception):
    """엑셀을 읽지 못한 이유. title = 짧은 제목, detail = 원인과 고치는 방법, tech = 원래 오류 문구"""

    def __init__(self, title, detail, tech=""):
        super().__init__(title)
        self.title, self.detail, self.tech = title, detail, tech


RESAVE = "엑셀에서 파일을 연 뒤 [파일] → [다른 이름으로 저장] → 'Excel 통합 문서(*.xlsx)'로 저장하고 다시 선택하세요."


def sheet_names(path):
    try:
        return pd.ExcelFile(path).sheet_names
    except Exception:
        return []


def explain_read_error(path, e):
    """엑셀 읽기 오류를 사람이 이해할 수 있는 원인과 해결 방법으로 바꾼다."""
    tech = f"{type(e).__name__}: {e}"[:400]
    ext = os.path.splitext(path)[1].lower()
    try:
        size = os.path.getsize(path)
        with open(path, "rb") as fh:
            head = fh.read(512)
    except Exception:
        size, head = None, b""

    if isinstance(e, FileNotFoundError) or size is None and not isinstance(e, PermissionError):
        return ReadProblem("파일을 찾을 수 없어요",
                           "파일이 옮겨졌거나 이름이 바뀌었거나 지워졌어요.\n"
                           "USB·네트워크 드라이브의 파일이라면 연결되어 있는지 확인하세요.", tech)
    if isinstance(e, PermissionError):
        return ReadProblem("파일을 열 수 없어요",
                           "다른 프로그램(엑셀, 한셀 등)이 이 파일을 쓰고 있거나 읽기 권한이 없어요.\n"
                           "파일을 닫은 뒤 오른쪽 위 새로고침 버튼으로 다시 읽으세요.\n"
                           "OneDrive·구글 드라이브 폴더라면 파일이 다 내려받아졌는지도 확인하세요.", tech)
    if size == 0:
        return ReadProblem("빈 파일이에요",
                           "파일 크기가 0바이트라 읽을 내용이 없어요.\n"
                           "저장이 끝나기 전에 복사됐거나 내려받기가 실패한 파일일 수 있어요.", tech)
    low = head.lstrip().lower()
    if low.startswith((b"<", b"\xef\xbb\xbf<")) or b"<html" in low or b"<table" in low:
        return ReadProblem("진짜 엑셀 파일이 아니에요",
                           "이름만 엑셀(.xls/.xlsx)이고 속은 웹 페이지(HTML) 형식이에요.\n"
                           "나이스(NEIS) 등 웹사이트에서 내려받은 파일이 이런 경우가 많아요.\n" + RESAVE, tech)
    if head.startswith(b"\xD0\xCF\x11\xE0"):  # 옛 .xls 또는 암호·문서보안이 걸린 파일의 형식
        if ext in (".xlsx", ".xlsm"):
            return ReadProblem("암호나 문서 보안이 걸린 파일이에요",
                               "파일에 열기 암호가 있거나 문서 보안(DRM)이 적용되어 내용을 읽을 수 없어요.\n"
                               "엑셀에서 열어 [파일] → [정보] → [통합 문서 보호]에서 암호를 지우고 저장하거나,\n"
                               "문서 보안 프로그램에서 보안을 해제한 사본을 만들어 선택하세요.", tech)
        return ReadProblem("옛 엑셀 형식(.xls)이에요",
                           "이 프로그램은 .xlsx 형식만 읽을 수 있어요.\n" + RESAVE, tech)
    if not head.startswith(b"PK"):
        return ReadProblem("엑셀 파일이 아니에요",
                           "엑셀(.xlsx) 형식으로 알아볼 수 없는 파일이에요.\n"
                           "CSV·한셀(.cell) 등 다른 형식이라면 엑셀에서 열어 .xlsx로 저장하세요.\n" + RESAVE, tech)
    if "zip" in str(e).lower() or "badzip" in type(e).__name__.lower():
        return ReadProblem("파일이 손상됐어요",
                           "엑셀 파일 내부가 깨져 있어 읽을 수 없어요.\n"
                           "엑셀에서 열리는지 확인하고, 열리면 " + RESAVE.split("뒤 ", 1)[1], tech)
    return ReadProblem("엑셀을 읽는 중 문제가 생겼어요",
                       "파일이 손상됐거나 이 프로그램이 지원하지 않는 내용이 들어 있을 수 있어요.\n"
                       "병합된 셀·그림·필터가 많은 파일이라면 값만 새 파일에 붙여 넣어 저장해 보세요.\n" + RESAVE, tech)


def read_items(path):
    """엑셀을 읽어 (df, 만들 PDF 목록)을 돌려준다. 실패하면 ReadProblem."""
    if not os.path.isfile(path):
        raise ReadProblem("파일을 찾을 수 없어요",
                          "파일이 옮겨졌거나 이름이 바뀌었거나 지워졌어요.\n"
                          f"찾은 위치: {os.path.normpath(path)}")
    try:
        df = pd.read_excel(path)
    except Exception as e:
        raise explain_read_error(path, e) from e

    df.columns = [str(c).strip() for c in df.columns]  # "이름 " 처럼 빈칸이 붙은 열 제목도 알아보게
    sheets = sheet_names(path)
    first = f"첫 번째 시트('{sheets[0]}')" if sheets else "첫 번째 시트"
    others = f"\n다른 시트({', '.join(sheets[1:4])}{' 등' if len(sheets) > 4 else ''})에 표가 있다면 " \
             "그 시트를 맨 앞으로 옮겨 저장하세요." if len(sheets) > 1 else ""

    if df.empty and len(df.columns) == 0:
        raise ReadProblem("내용이 없는 엑셀이에요",
                          f"이 프로그램은 {first}만 읽는데, 그 시트가 비어 있어요." + others)
    try:
        items = plan_rows(df)
    except Exception as e:
        raise ReadProblem("표 내용을 처리하지 못했어요",
                          "학년·반·번호 열에 예상하지 못한 값이 있을 수 있어요.\n"
                          "숫자가 들어가야 할 칸에 글자나 수식 오류(#N/A 등)가 없는지 확인하세요.",
                          f"{type(e).__name__}: {e}"[:400]) from e
    if items is None:
        cols = [c for c in df.columns]
        unnamed = sum(c.startswith("Unnamed") for c in cols)
        shown = ", ".join(c for c in cols if not c.startswith("Unnamed"))[:200] or "(없음)"
        if unnamed >= max(1, len(cols) // 2):
            why = ("1행이 표의 열 제목(이름, 학년 등)이 아닌 것 같아요.\n"
                   "표 위에 제목·날짜 같은 줄이 있다면 지워서 열 제목이 1행에 오게 하세요.")
        else:
            why = "학생 이름이 들어 있는 열을 찾지 못했어요."
        raise ReadProblem("이름 열을 찾지 못했어요",
                          f"{why}\n열 제목이 다음 중 하나여야 해요: {', '.join(NAME_KEYS)}\n"
                          f"지금 {first}의 열 제목: {shown}" + others)
    if not items:
        raise ReadProblem("학생이 한 명도 없어요",
                          f"열 제목은 찾았지만 {first}에 학생 줄이 없어요." + others)
    return df, items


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
IC_FOLDER, IC_REFRESH, IC_DOC, IC_PHOTO = "\uE8B7", "\uE72C", "\uE8A5", "\uE91B"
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
        s.configure("BigIconWarn.TLabel", background=CARD, foreground=WARNING, font=(ICON_FONT, 40))
        s.configure("Detail.TLabel", background=CARD, foreground=INK_SOFT, font=f(10))
        s.configure("Tech.TLabel", background=CARD, foreground=INK_MUTED, font=f(9))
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
        s.map("Seg.TRadiobutton", foreground=[("disabled", "#C9CDD4"), ("selected", INK), ("active", INK)],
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
        self.label = ttk.Label(self, text=label, style="Card.Soft.TLabel")
        self.label.pack(anchor="w")

    def set(self, value, warn=False, label=None):
        self.num.configure(text=str(value), style="NumWarn.TLabel" if warn else "Num.TLabel")
        if label:
            self.label.configure(text=label)


# ======================= 화면: 앱 =======================
class App:
    def __init__(self, root):
        self.root = root
        root.title(f"{APP_NAME_KO} {VER}")
        root.configure(bg=APP_BG)
        self.theme = Theme(root)
        S = self.theme.S
        root.geometry(f"{round(1180 * S)}x{round(780 * S)}")
        root.minsize(round(1040 * S), round(740 * S))

        self.excel = tk.StringVar()
        self.dest_mode = tk.StringVar(value="same")
        self.dest = tk.StringVar()
        self.has_logo = os.path.exists(LOGO_PATH)
        self.watermark = tk.BooleanVar(value=self.has_logo)
        self.logo_mode = tk.StringVar(value="default" if self.has_logo else "custom")
        self.logo_file = tk.StringVar()
        self.output_mode = tk.StringVar(value="each")   # each: 학생별 파일 / one: 한 파일로
        self.open_after = tk.BooleanVar(value=True)

        self.df = None
        self.items = []
        self.last_out = ""
        self.last_file = ""      # 한 파일로 만들었을 때 그 파일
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
        ttk.Label(card, text="PDF", style="Card.Head.TLabel").pack(anchor="w", pady=(0, px(8)))
        self.out_seg = Segmented(card, self.output_mode, [("each", "학생별 파일"), ("one", "한 파일로")],
                                 self.on_output_mode)
        self.out_seg.pack(fill="x")
        self.out_hint = ttk.Label(card, style="Card.Soft.TLabel")
        self.out_hint.pack(anchor="w", pady=(px(6), px(8)))
        self.wm_switch = ttk.Checkbutton(card, text="  로고 워터마크", variable=self.watermark,
                                         style="Switch.TCheckbutton", command=self.on_logo_change)
        self.wm_switch.pack(anchor="w")
        # 워터마크를 켰을 때만: [기본 로고 | 내 그림] + 내 그림 선택
        self.logo_box = ttk.Frame(card, style="Surface.TFrame")
        self.logo_seg = Segmented(self.logo_box, self.logo_mode, [("default", "기본 로고"), ("custom", "내 그림")],
                                  self.on_logo_change)
        self.logo_seg.pack(fill="x")
        self.logo_tile = PathTile(self.logo_box, self.logo_file, self.pick_logo, "로고 그림 선택", icon=IC_PHOTO)
        self.logo_hint = ttk.Label(self.logo_box, text="기본 로고만큼 옅게 맞춰 넣어요", style="Card.Soft.TLabel")
        self.open_switch = ttk.Checkbutton(card, text="  끝나면 폴더 열기", variable=self.open_after,
                                           style="Switch.TCheckbutton")
        self.open_switch.pack(anchor="w")
        self.on_output_mode(initial=True)
        self.on_logo_change(initial=True)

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
        self.empty_icon = ttk.Label(self.empty, text=IC_DOC, style="BigIcon.TLabel")
        self.empty_icon.pack()
        self.empty_text = ttk.Label(self.empty, style="Big.TLabel", justify="center")
        self.empty_text.pack(pady=(px(10), 0))
        # 읽기 실패 때만: 원인·해결 방법(자세히) + 원래 오류 문구(작게)
        self.empty_detail = ttk.Label(self.empty, style="Detail.TLabel", justify="left", wraplength=px(560))
        self.empty_tech = ttk.Label(self.empty, style="Tech.TLabel", justify="left", wraplength=px(560))
        self.empty_btns = ttk.Frame(self.empty, style="Surface.TFrame")
        self.empty_btns.pack(pady=(px(16), 0))
        self.empty_btn = ttk.Button(self.empty_btns, text="엑셀 선택", style="Card.Accent.TButton",
                                    command=self.pick_excel)
        self.empty_btn.pack(side="left")
        self.copy_btn = ttk.Button(self.empty_btns, text="오류 내용 복사", style="Card.Ghost.TButton",
                                   command=self.copy_problem)
        self.problem_text = ""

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
    def show_empty(self, text, button="엑셀 선택", problem=None):
        """빈 화면. problem(ReadProblem)이 있으면 원인·해결 방법과 원래 오류 문구까지 보여준다."""
        self.tree.delete(*self.tree.get_children())
        px = self.theme.px
        self.empty_text.configure(text=text)
        self.empty_btn.configure(text=button)
        for w in (self.empty_detail, self.empty_tech, self.copy_btn):
            w.pack_forget()
        self.empty_btns.pack_forget()
        self.empty_icon.configure(text="\uE7BA" if problem else IC_DOC,  # 경고 / 문서
                                  style="BigIconWarn.TLabel" if problem else "BigIcon.TLabel")
        self.problem_text = ""
        if problem:
            self.empty_detail.configure(text=problem.detail)
            self.empty_detail.pack(pady=(px(12), 0))
            if problem.tech:
                self.empty_tech.configure(text=f"오류 문구: {problem.tech}")
                self.empty_tech.pack(pady=(px(10), 0))
            self.problem_text = "\n".join(p for p in (
                f"파일: {self.excel.get().strip()}", problem.title, problem.detail,
                f"오류 문구: {problem.tech}" if problem.tech else "") if p)
            self.copy_btn.pack(side="left", padx=(px(8), 0))
        self.empty_btns.pack(pady=(px(16), 0))
        self.empty.place(relx=0.5, rely=0.5, anchor="center")
        for t in self.stat.values():
            t.set("–")

    def copy_problem(self):
        if self.problem_text:
            self.root.clipboard_clear()
            self.root.clipboard_append(self.problem_text)
            self.set_status("오류 내용 복사됨", INK_SOFT)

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

    def combined(self):
        return self.output_mode.get() == "one"

    def on_output_mode(self, initial=False):
        self.out_hint.configure(text="학번 순서로 이어 붙인 PDF 한 개" if self.combined() else "학생마다 PDF 한 개")
        if initial:
            return
        self.sync_dup()
        if self.items:
            self.show_items()
        self.update_chips()
        self.update_idle_status()

    def sync_dup(self):
        """이름이 겹친 학생: 학생별 파일이면 서로 덮어쓰므로 막고, 한 파일이면 그대로 넣는다."""
        for it in self.items:
            if it["dup"] and self.combined() and it["state"] == "dup":
                it["state"] = "ok"
            elif it["dup"] and not self.combined():
                it["state"] = "dup"

    def on_logo_change(self, initial=False):
        px = self.theme.px
        if not self.has_logo:
            self.logo_seg.buttons[0].state(["disabled"])
        if self.watermark.get():
            self.logo_box.pack(fill="x", pady=(px(4), px(10)), before=self.open_switch)
        else:
            self.logo_box.pack_forget()
        if self.logo_mode.get() == "custom":
            self.logo_tile.pack(fill="x", pady=(px(10), 0))
            self.logo_hint.pack(anchor="w", pady=(px(4), 0))
        else:
            self.logo_tile.pack_forget()
            self.logo_hint.pack_forget()
        if not initial:
            self.update_idle_status()

    def logo_ready(self):
        if not self.watermark.get():
            return True
        if self.logo_mode.get() == "default":
            return self.has_logo
        return os.path.isfile(self.logo_file.get().strip())

    def pick_logo(self):
        if self.worker:
            return
        cur = self.logo_file.get().strip()
        path = filedialog.askopenfilename(
            title="워터마크로 쓸 그림", initialdir=os.path.dirname(cur) if cur else None,
            filetypes=[("그림", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("모든 파일", "*.*")])
        if not path:
            return
        try:
            load_picture(path)
        except Exception:
            self.set_status("그림을 열 수 없어요 · PNG·JPG 파일을 고르세요", DANGER)
            return
        self.logo_file.set(os.path.normpath(path))
        self.logo_mode.set("custom")
        self.watermark.set(True)
        self.on_logo_change()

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
        else:
            try:
                df, items = read_items(path)
            except ReadProblem as p:
                self.show_empty(p.title, "다른 파일 선택", problem=p)
                self.set_status(f"읽기 실패 · {p.title}", DANGER)
            except Exception as e:  # 예상하지 못한 오류도 원인 설명과 함께
                p = explain_read_error(path, e)
                self.show_empty(p.title, "다른 파일 선택", problem=p)
                self.set_status(f"읽기 실패 · {p.title}", DANGER)
            else:
                self.df, self.items = df, items
                self.sync_dup()
                self.empty.place_forget()
                self.show_items()
                self.update_idle_status()
        self.update_chips()
        self.update_run()

    def show_items(self):
        """목록. 한 파일로 만들 때는 '파일 이름' 대신 그 파일 안에서의 순서(학번 순)를 보여준다."""
        self.tree.delete(*self.tree.get_children())
        one = self.combined()
        self.tree.heading("file", text="PDF 안 순서" if one else "파일 이름")
        order = {i: n for n, i in enumerate(sorted(self.todo(), key=lambda i: student_order(i, self.items[i])), 1)}
        for i, it in enumerate(self.items):
            if not it["name"]:
                last = "이름 없음"
            elif one:
                last = f"{order[i]}번째" if i in order else ""
            else:
                last = it["file"]
            self.tree.insert("", "end", iid=str(i), tags=self.tags(i), values=(
                it["name"] or "–", "" if it["grade"] is None else it["grade"],
                "" if it["cls"] is None else it["cls"], "" if it["num"] is None else it["num"], last))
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
        dup = sum(it["dup"] for it in self.items)
        self.stat["all"].set(len(self.items))
        self.stat["todo"].set(len(self.todo()), label="넣을 학생" if self.combined() else "만들 PDF")
        self.stat["skip"].set(c["skip"], warn=c["skip"] > 0)
        self.stat["dup"].set(dup, warn=dup > 0 and not self.combined())

    def update_chips(self):
        for w in self.chips.winfo_children():
            w.destroy()
        out = self.out_dir()
        sample = next((it["file"] for it in self.items if it["state"] != "skip"), None)
        if sample and self.combined():
            sample = combined_name(self.excel_title())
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

    def excel_title(self):
        return os.path.splitext(os.path.basename(self.excel.get().strip()))[0]

    def update_idle_status(self):
        if self.worker or not self.items:
            return
        dup = sum(it["state"] == "dup" for it in self.items)
        n = len(self.todo())
        if dup:
            self.set_status(f"이름 겹침 {dup}개 · 학번이나 학년·반·번호 필요", DANGER)
        elif not self.out_dir():
            self.set_status("저장할 폴더 선택", WARNING)
        elif not self.logo_ready():
            self.set_status("워터마크로 쓸 그림 선택", WARNING)
        elif n and self.combined():
            self.set_status(f"{n}명 → PDF 1개 생성 예정")
        elif n:
            self.set_status(f"{n}개 생성 예정")
        else:
            self.set_status("만들 PDF 없음", INK_SOFT)
        self.update_run()

    def update_run(self):
        if self.worker:
            return
        ok = (bool(self.todo()) and not any(it["state"] == "dup" for it in self.items) and bool(self.out_dir())
              and self.logo_ready())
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
        self.logo_tile.set_enabled(not busy)
        self.wm_switch.state(state)
        for b in self.dest_seg.buttons + self.out_seg.buttons + self.logo_seg.buttons:
            b.state(state)
        if not self.has_logo:
            self.logo_seg.buttons[0].state(["disabled"])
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
        try:  # 워터마크는 한 번만 준비해 모든 쪽에 같이 쓴다
            PDF_OPTIONS["watermark"] = None if not self.watermark.get() else (
                prepare_watermark(LOGO_PATH, custom=False) if self.logo_mode.get() == "default"
                else prepare_watermark(self.logo_file.get().strip(), custom=True))
        except Exception:
            self.set_status("워터마크 그림을 읽지 못했어요 · 다른 그림 선택", DANGER)
            return
        self.sync_dup()
        for i in self.todo():
            self.items[i]["state"] = "ok"
        self.show_items()
        todo = [(i, self.items[i]) for i in self.todo()]
        title = self.excel_title()
        combined = self.combined()
        self.last_out = out
        self.last_file = os.path.join(out, combined_name(title)) if combined else ""
        self.stop_event.clear()
        self.worker = threading.Thread(target=self.generate,
                                       args=(out, todo, list(self.df.columns), title, combined), daemon=True)
        self.set_busy(True)
        self.set_status("PDF 만드는 중", INK_SOFT, f"0/{len(todo)}")
        self.worker.start()
        self.root.after(100, self.poll)

    def generate(self, out, todo, columns, title, combined):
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
        if combined:
            self.generate_one(out, todo, columns, title)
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
        put(("end", made, failed, self.stop_event.is_set(), False))

    def generate_one(self, out, todo, columns, title):
        """작업 스레드: 학번 순서로 한 캔버스에 이어 그린 뒤 마지막에 한 번 저장한다.
        중지하면 반쪽짜리 파일이 남지 않도록 저장하지 않는다."""
        put = self.events.put
        path = os.path.join(out, combined_name(title))
        c = new_canvas(path, title, title, bookmarks=True)
        made = failed = 0
        order = sorted(todo, key=lambda p: student_order(*p))
        for n, (i, it) in enumerate(order, 1):
            if self.stop_event.is_set():
                break
            start = len(c._pages)
            try:
                add_student(c, it, columns, title)
                made += 1
                put(("row", i, "done"))
            except Exception:
                c.drop_pages_from(start)  # 반쯤 그린 쪽은 버리고 다음 학생으로
                failed += 1
                put(("row", i, "error"))
            put(("progress", n, len(todo)))
        stopped = self.stop_event.is_set()
        if made and not stopped:
            put(("saving",))
            try:
                c.showOutline()  # 파일을 열면 왼쪽에 학생 책갈피가 보이도록
                c.save()
            except PermissionError:
                put(("fail", f"{os.path.basename(path)} 이(가) 열려 있어요 · 닫고 다시"))
                return
            except Exception as e:
                put(("fail", f"PDF 저장 실패: {str(e)[:60]}"))
                return
        put(("end", made, failed, stopped, True))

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
                elif kind == "saving":
                    self.set_status("PDF 파일 저장 중", INK_SOFT)
                elif kind == "fail":
                    self.undo_done()
                    self.finish()
                    self.set_status(ev[1], DANGER)
                elif kind == "end":
                    _, made, failed, stopped, combined = ev
                    if combined and stopped:  # 합친 파일은 저장하지 않았으므로 '완료' 표시를 되돌림
                        self.undo_done()
                    self.finish()
                    if combined and stopped:
                        self.set_status("중지 · 합친 PDF는 만들지 않음", WARNING)
                    elif combined and failed:
                        self.set_status(f"{made}명 PDF 1개로 생성 · {failed}명 실패", WARNING)
                    elif combined:
                        self.set_status(f"{made}명 · PDF 1개 생성 완료", SUCCESS)
                    elif stopped:
                        self.set_status(f"{made}개 생성 후 중지", WARNING)
                    elif failed:
                        self.set_status(f"{made}개 생성 · {failed}개 실패", WARNING)
                    else:
                        self.set_status(f"{made}개 생성 완료", SUCCESS)
                    if made and not (combined and stopped):
                        self.open_btn.grid(row=0, column=1, sticky="e", padx=(0, self.theme.px(10)))
                        if self.open_after.get() and not stopped:
                            open_path(self.last_out)
        except queue.Empty:
            pass
        if self.worker is not None:
            self.root.after(100, self.poll)

    def undo_done(self):
        """합친 파일을 저장하지 못했을 때: '완료'로 바꾼 줄을 다시 '만들 것'으로"""
        if not self.last_file:
            return
        for i, it in enumerate(self.items):
            if it["state"] == "done":
                it["state"] = "ok"
                self.tree.item(str(i), tags=self.tags(i))

    def finish(self):
        self.worker = None
        self.set_busy(False)
        self.update_stats()
        self.update_run()

    def open_selected(self, _e=None):
        sel = self.tree.selection()
        if sel and self.last_out:
            it = self.items[int(sel[0])]
            path = self.last_file or os.path.join(self.last_out, it["file"])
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
