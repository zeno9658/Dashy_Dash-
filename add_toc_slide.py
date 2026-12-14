#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
プレゼンテーションに目次スライドを追加するスクリプト
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import os

# カラーテーマ
DARK_BG = RGBColor(30, 30, 46)
ACCENT_COLOR = RGBColor(137, 180, 250)
TEXT_WHITE = RGBColor(255, 255, 255)
TEXT_GRAY = RGBColor(200, 200, 200)
ACCENT_GREEN = RGBColor(166, 227, 161)

def set_slide_background(slide, color):
    """スライドの背景色を設定"""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_title_text(slide, text, left, top, width, height, font_size=44, bold=True, color=TEXT_WHITE):
    """タイトルテキストを追加"""
    shape = slide.shapes.add_textbox(left, top, width, height)
    tf = shape.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.alignment = PP_ALIGN.CENTER
    return shape

def add_toc_item(slide, number, text, left, top, width, height, font_size=24, color=TEXT_WHITE):
    """目次項目を追加"""
    shape = slide.shapes.add_textbox(left, top, width, height)
    tf = shape.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = f"{number}. {text}"
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.alignment = PP_ALIGN.LEFT
    return shape

def add_toc_slide():
    """目次スライドを追加"""
    # 既存のプレゼンテーションを開く
    pptx_path = "/Users/nagase/dashy/user-data/presentation.pptx"
    prs = Presentation(pptx_path)
    
    # 空白レイアウトを取得
    blank_layout = prs.slide_layouts[6]
    
    # 新しいスライドを作成（一時的に最後に追加）
    toc_slide = prs.slides.add_slide(blank_layout)
    set_slide_background(toc_slide, DARK_BG)
    
    # タイトル
    add_title_text(toc_slide, "目次",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=44)
    
    # 目次項目
    toc_items = [
        "背景と目的",
        "使用したツールの紹介",
        "システム構成と実装画面",
        "実装した機能",
        "遭遇した課題と解決策",
        "まとめ"
    ]
    
    start_top = Inches(1.8)
    item_height = Inches(0.7)
    
    for i, item in enumerate(toc_items):
        add_toc_item(toc_slide, i + 1, item,
                     Inches(2), start_top + (item_height * i),
                     Inches(9), Inches(0.6),
                     font_size=28, color=TEXT_WHITE)
    
    # スライドを2番目の位置に移動するために、XMLを操作
    # スライドリストを取得
    slide_id_list = prs.slides._sldIdLst
    
    # 最後に追加されたスライドのIDを取得
    last_slide_id = slide_id_list[-1]
    
    # 最後のスライドを削除してから2番目の位置に挿入
    slide_id_list.remove(last_slide_id)
    slide_id_list.insert(1, last_slide_id)  # インデックス1が2枚目
    
    # 保存
    prs.save(pptx_path)
    print(f"目次スライドを2枚目に追加しました: {pptx_path}")
    print(f"スライド数: {len(prs.slides)}")

if __name__ == "__main__":
    add_toc_slide()
