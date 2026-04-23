#!/usr/bin/env python3
"""毎月の読書ポートフォリオPPTXを自動生成するスクリプト（APIキー不要版）"""

import argparse
import json
import os
import sys
import tempfile
from datetime import datetime

import requests
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

# ── 固定情報 ──────────────────────────────────────────────────
STUDENT_CLASS = "3-LG3"
STUDENT_ID    = "240106"
STUDENT_NAME  = "渡邊蒼士"
OUTPUT_DIR    = os.path.dirname(os.path.abspath(__file__))
BOOKS_JSON    = os.path.join(OUTPUT_DIR, "books_data.json")

# ── 色定義 ────────────────────────────────────────────────────
BG_COLOR   = RGBColor(0xF5, 0xF5, 0xF0)
DARK_BLUE  = RGBColor(0x00, 0x33, 0x66)
YELLOW     = RGBColor(0xFF, 0xCC, 0x00)
RED        = RGBColor(0xCC, 0x00, 0x00)
DARK_GRAY  = RGBColor(0x32, 0x32, 0x32)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)


# ─────────────────────────────────────────────────────────────
def load_book(month: int) -> dict:
    """books_data.json から該当月のデータを取得"""
    with open(BOOKS_JSON, encoding="utf-8") as f:
        books = json.load(f)
    for b in books:
        if b["month"] == month:
            return b
    raise ValueError(f"{month}月のデータが books_data.json に見つかりません")


def fetch_book_cover(query: str) -> str | None:
    """Google Books API から書影を取得し tempファイルに保存してパスを返す"""
    url = (
        "https://www.googleapis.com/books/v1/volumes"
        f"?q={requests.utils.quote(query)}&maxResults=5"
    )
    try:
        resp = requests.get(url, timeout=10)
        data = resp.json()
        for item in data.get("items", []):
            links = item.get("volumeInfo", {}).get("imageLinks", {})
            cover = links.get("thumbnail") or links.get("smallThumbnail")
            if cover:
                cover = cover.replace("http://", "https://").replace("zoom=1", "zoom=3")
                img = requests.get(cover, timeout=10)
                if img.status_code == 200:
                    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".jpg")
                    tmp.write(img.content)
                    tmp.close()
                    return tmp.name
    except Exception as e:
        print(f"[警告] 書影取得失敗: {e}", file=sys.stderr)
    return None


# ─────────────────────────────────────────────────────────────
def _add_rect(slide, left, top, w, h, fill=None, line=None):
    shape = slide.shapes.add_shape(1, left, top, w, h)
    shape.line.fill.background()
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    else:
        shape.fill.background()
    if line:
        shape.line.color.rgb = line
    else:
        shape.line.fill.background()
    return shape


def _add_text(slide, left, top, w, h, text, size, bold=False,
              color=None, align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(left, top, w, h)
    tb.word_wrap = wrap
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = color
    return tb


def _add_section(slide, left, top, w, header, body):
    """ヘッダー（紺色・太字）＋本文のブロックを追加し、次の y 座標を返す"""
    hdr_h = Inches(0.27)
    _add_text(slide, left, top, w, hdr_h, header, 16, bold=True, color=DARK_BLUE)
    bdy_top = top + hdr_h
    bdy_h   = Inches(0.88)
    _add_text(slide, left, bdy_top, w, bdy_h, body, 13, color=DARK_GRAY)
    return bdy_top + bdy_h + Inches(0.06)


# ─────────────────────────────────────────────────────────────
def build_pptx(book: dict, cover_path: str | None, month: int, year: int) -> str:
    prs = Presentation()
    prs.slide_width  = Inches(10)
    prs.slide_height = Inches(7.5)

    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    # 背景
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = BG_COLOR

    # ── 左カラム ──────────────────────────────────────────────
    # 書影
    if cover_path:
        try:
            slide.shapes.add_picture(
                cover_path,
                Inches(0.84), Inches(1.84), Inches(2.66), Inches(3.92)
            )
        except Exception as e:
            print(f"[警告] 書影挿入失敗: {e}", file=sys.stderr)

    # 黄色ボックス（読破時間）
    yb = _add_rect(slide, Inches(0), Inches(0.78), Inches(3.6), Inches(0.52), fill=YELLOW)
    tf = yb.text_frame
    tf.word_wrap = False
    p  = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = f"【 読破までの時間：約{book['reading_days']}日間 】"
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = DARK_GRAY

    # ── 右カラム ──────────────────────────────────────────────
    RL  = Inches(3.75)   # 右カラム左端
    RW  = Inches(6.05)   # 右カラム幅

    # 日付
    _add_text(slide, RL, Inches(0.12), Inches(3.2), Inches(0.42),
              f"{year}年{month}月20日提出", 18, bold=True, color=DARK_GRAY)

    # 学籍番号・氏名
    _add_text(slide, RL + Inches(3.2), Inches(0.12), Inches(2.85), Inches(0.42),
              f"{STUDENT_CLASS}  ({STUDENT_ID})  {STUDENT_NAME}",
              20, bold=True, color=DARK_BLUE, align=PP_ALIGN.RIGHT)

    # 書名ボックス（紺地・白文字）
    title_box = _add_rect(slide, RL, Inches(0.6), RW, Inches(1.0), fill=DARK_BLUE)
    tf = title_box.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    r1 = p1.add_run()
    r1.text = f"『{book['title']}』"
    r1.font.size = Pt(24)
    r1.font.bold = True
    r1.font.color.rgb = WHITE
    p2 = tf.add_paragraph()
    r2 = p2.add_run()
    r2.text = f"{book['author']}：著　（{book['publisher']}）"
    r2.font.size = Pt(14)
    r2.font.color.rgb = WHITE

    # 5セクション
    SL  = RL + Inches(0.05)
    SW  = RW - Inches(0.1)
    cur = Inches(1.68)

    sections = [
        ("① 読んだきっかけ",       book["occasion"]),
        ("② あらすじ・内容",       book["summary"]),
        ("③ 心に残った一節",       book["memorable"]),
        ("④ 感想・学んだこと",     book["reflection"]),
        ("⑤ こんな人におすすめ！", book["recommendation"]),
    ]
    for hdr, bdy in sections:
        cur = _add_section(slide, SL, cur, SW, hdr, bdy)

    # ハッシュタグ
    _add_text(slide, SL, Inches(7.0), SW, Inches(0.45),
              book["hashtags"], 15, bold=True, color=RED)

    # ── 保存 ─────────────────────────────────────────────────
    month_ja  = ["1月","2月","3月","4月","5月","6月",
                 "7月","8月","9月","10月","11月","12月"][month - 1]
    out_name  = f"{month_ja}_lg3_{STUDENT_NAME}.pptx"
    out_path  = os.path.join(OUTPUT_DIR, out_name)
    prs.save(out_path)
    return out_path


# ─────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="読書ポートフォリオ自動生成")
    parser.add_argument("--month", type=int, default=datetime.now().month,
                        help="対象月（1〜12）。省略時は今月")
    parser.add_argument("--year",  type=int, default=datetime.now().year,
                        help="対象年。省略時は今年")
    args = parser.parse_args()
    month, year = args.month, args.year

    print(f"[1/3] {year}年{month}月のデータを読み込み中...")
    book = load_book(month)
    print(f"  → 『{book['title']}』/ {book['author']} / {book['publisher']}")

    print("[2/3] 書影を取得中...")
    cover = fetch_book_cover(book["google_books_query"])
    print(f"  → {'取得成功' if cover else '取得失敗（書影なしで続行）'}")

    print("[3/3] PPTXを生成中...")
    out = build_pptx(book, cover, month, year)
    print(f"  → 完成: {out}")

    if cover and os.path.exists(cover):
        os.unlink(cover)

    print("\n✅ 完了しました！")


if __name__ == "__main__":
    main()
