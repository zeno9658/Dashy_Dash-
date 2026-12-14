#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
知能情報コース サービスダッシュボード構築プロジェクト 発表スライド生成スクリプト
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import os

# スライドサイズ（16:9）
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

# カラーテーマ
DARK_BG = RGBColor(30, 30, 46)
ACCENT_COLOR = RGBColor(137, 180, 250)
TEXT_WHITE = RGBColor(255, 255, 255)
TEXT_GRAY = RGBColor(200, 200, 200)
ACCENT_GREEN = RGBColor(166, 227, 161)
ACCENT_ORANGE = RGBColor(250, 179, 135)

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

def add_body_text(slide, text, left, top, width, height, font_size=20, color=TEXT_WHITE, align=PP_ALIGN.LEFT):
    """本文テキストを追加"""
    shape = slide.shapes.add_textbox(left, top, width, height)
    tf = shape.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.alignment = align
    return shape

def add_bullet_points(slide, items, left, top, width, height, font_size=18, color=TEXT_WHITE):
    """箇条書きを追加"""
    shape = slide.shapes.add_textbox(left, top, width, height)
    tf = shape.text_frame
    tf.word_wrap = True
    
    for i, item in enumerate(items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.space_before = Pt(8)
        p.space_after = Pt(8)
    return shape

def create_presentation():
    """プレゼンテーションを作成"""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    
    # レイアウト（空白スライド）
    blank_layout = prs.slide_layouts[6]
    
    # ============================================
    # スライド1: タイトル
    # ============================================
    slide1 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide1, DARK_BG)
    
    add_title_text(slide1, "コースサービスダッシュボード", 
                   Inches(0.5), Inches(2), Inches(12.333), Inches(1), 
                   font_size=48)
    
    add_body_text(slide1, "〜 一般ユーザ向け知能情報コースサービス一覧の構築 〜",
                  Inches(0.5), Inches(3.2), Inches(12.333), Inches(0.6),
                  font_size=24, color=TEXT_GRAY, align=PP_ALIGN.CENTER)
    
    add_body_text(slide1, "担当：2名チーム",
                  Inches(0.5), Inches(5), Inches(12.333), Inches(0.5),
                  font_size=20, color=ACCENT_COLOR, align=PP_ALIGN.CENTER)
    
    add_body_text(slide1, "2024年11月 〜 2025年1月",
                  Inches(0.5), Inches(5.6), Inches(12.333), Inches(0.5),
                  font_size=18, color=TEXT_GRAY, align=PP_ALIGN.CENTER)
    
    # ============================================
    # スライド2: 背景と目的
    # ============================================
    slide2 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide2, DARK_BG)
    
    add_title_text(slide2, "背景と目的",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    add_body_text(slide2, "背景",
                  Inches(0.8), Inches(1.3), Inches(5), Inches(0.5),
                  font_size=24, color=ACCENT_GREEN)
    
    add_bullet_points(slide2, [
        "既存の管理者向けダッシュボードが存在",
        "（http://dashboard.ie.u-ryukyu.ac.jp/）",
        "一般学生が使いやすいサービス一覧が不足",
        "情報が分散していて探しにくい状況"
    ], Inches(0.8), Inches(1.8), Inches(5.5), Inches(2))
    
    add_body_text(slide2, "目的",
                  Inches(0.8), Inches(4.2), Inches(5), Inches(0.5),
                  font_size=24, color=ACCENT_ORANGE)
    
    add_bullet_points(slide2, [
        "一般ユーザ向けのサービス一覧を作成",
        "Dockerコンテナで配布・再現性を確保",
        "設定が消えない永続化構成を実現"
    ], Inches(0.8), Inches(4.7), Inches(5.5), Inches(2))
    
    # ============================================
    # スライド3: Dashyとは
    # ============================================
    slide3 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide3, DARK_BG)
    
    add_title_text(slide3, "使用ツール：Dashy",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    add_body_text(slide3, "Dashyとは？",
                  Inches(0.8), Inches(1.3), Inches(5), Inches(0.5),
                  font_size=24, color=ACCENT_COLOR)
    
    add_bullet_points(slide3, [
        "オープンソースのセルフホスト型ダッシュボード",
        "自宅サーバーやNAS管理者向けに開発",
        "YAMLファイルで設定可能",
        "Docker対応で簡単デプロイ"
    ], Inches(0.8), Inches(1.9), Inches(5.5), Inches(2))
    
    add_body_text(slide3, "主な特徴",
                  Inches(0.8), Inches(4.2), Inches(5), Inches(0.5),
                  font_size=24, color=ACCENT_GREEN)
    
    add_bullet_points(slide3, [
        "カスタマイズ可能なUI",
        "サービスへのクイックアクセス",
        "ステータスチェック機能",
        "複数ページ対応"
    ], Inches(0.8), Inches(4.7), Inches(5.5), Inches(2))
    
    # ============================================
    # スライド4: システム構成
    # ============================================
    slide4 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide4, DARK_BG)
    
    add_title_text(slide4, "システム構成",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    add_body_text(slide4, "構成要素",
                  Inches(0.8), Inches(1.3), Inches(5), Inches(0.5),
                  font_size=24, color=ACCENT_COLOR)
    
    add_bullet_points(slide4, [
        "Dockerコンテナ内でDashyを起動",
        "ホスト側フォルダをマウントして設定永続化",
        "localhost:8080 でアクセス可能"
    ], Inches(0.8), Inches(1.9), Inches(6), Inches(1.8))
    
    add_body_text(slide4, "ファイル構成",
                  Inches(0.8), Inches(4), Inches(5), Inches(0.5),
                  font_size=24, color=ACCENT_GREEN)
    
    add_bullet_points(slide4, [
        "conf.yml - メイン設定ファイル",
        "work.yml - 利用者向けページ",
        "infra.yml - 管理者向けページ",
        "home.yml - ホームページ"
    ], Inches(0.8), Inches(4.5), Inches(6), Inches(2))
    
    # ============================================
    # スライド5: ホームページ画面
    # ============================================
    slide5 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide5, DARK_BG)
    
    add_title_text(slide5, "ダッシュボード：ホーム画面",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    # スクリーンショット追加
    home_img_path = "/Users/nagase/dashy/home.png"
    if os.path.exists(home_img_path):
        slide5.shapes.add_picture(home_img_path, Inches(1.5), Inches(1.3), width=Inches(10.3))
    
    # ============================================
    # スライド6: 利用者向けページ
    # ============================================
    slide6 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide6, DARK_BG)
    
    add_title_text(slide6, "ダッシュボード：利用者向けページ",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    # スクリーンショット追加
    work_img_path = "/Users/nagase/dashy/work.png"
    if os.path.exists(work_img_path):
        slide6.shapes.add_picture(work_img_path, Inches(1.5), Inches(1.3), width=Inches(10.3))
    
    # ============================================
    # スライド7: 管理者向けページ
    # ============================================
    slide7 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide7, DARK_BG)
    
    add_title_text(slide7, "ダッシュボード：管理者向けページ",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    # スクリーンショット追加
    infra_img_path = "/Users/nagase/dashy/infra.png"
    if os.path.exists(infra_img_path):
        slide7.shapes.add_picture(infra_img_path, Inches(1.5), Inches(1.3), width=Inches(10.3))
    
    # ============================================
    # スライド8: 実装した機能一覧
    # ============================================
    slide8 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide8, DARK_BG)
    
    add_title_text(slide8, "実装した機能",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    add_body_text(slide8, "利用者向けコンテンツ",
                  Inches(0.5), Inches(1.2), Inches(6), Inches(0.5),
                  font_size=22, color=ACCENT_COLOR)
    
    add_bullet_points(slide8, [
        "コース履修情報・時間割",
        "研究室紹介・オフィスアワー",
        "インストール大会・システム申請",
        "Mattermost・図書館",
        "知能情報コースYoutube"
    ], Inches(0.5), Inches(1.7), Inches(5.8), Inches(2.5), font_size=16)
    
    add_body_text(slide8, "AIサービス一覧",
                  Inches(6.8), Inches(1.2), Inches(6), Inches(0.5),
                  font_size=22, color=ACCENT_GREEN)
    
    add_bullet_points(slide8, [
        "各種生成AI（ChatGPT, Claude, Gemini等）",
        "コーディング支援AI（GitHub Copilot等）",
        "議事録AI（Notta, tldv等）"
    ], Inches(6.8), Inches(1.7), Inches(5.8), Inches(2), font_size=16)
    
    add_body_text(slide8, "その他機能",
                  Inches(0.5), Inches(4.5), Inches(6), Inches(0.5),
                  font_size=22, color=ACCENT_ORANGE)
    
    add_bullet_points(slide8, [
        "複数ページ構成（Work / Infra / Home）",
        "ステータスチェック機能",
        "時計ウィジェット",
        "ダークテーマUI"
    ], Inches(0.5), Inches(5), Inches(5.8), Inches(2), font_size=16)
    
    # ============================================
    # スライド9: 課題と解決策
    # ============================================
    slide9 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide9, DARK_BG)
    
    add_title_text(slide9, "遭遇した課題と解決策",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    # 課題1
    add_body_text(slide9, "課題1: statuscheck機能でコンテナ強制終了",
                  Inches(0.5), Inches(1.3), Inches(12), Inches(0.5),
                  font_size=20, color=ACCENT_ORANGE)
    add_body_text(slide9, "→ 一度に多くのチェックを実行せず、1個ずつ設定して切り分け",
                  Inches(0.8), Inches(1.8), Inches(12), Inches(0.4),
                  font_size=18, color=TEXT_GRAY)
    
    # 課題2
    add_body_text(slide9, "課題2: 複数ページが動作しない",
                  Inches(0.5), Inches(2.5), Inches(12), Inches(0.5),
                  font_size=20, color=ACCENT_ORANGE)
    add_body_text(slide9, "→ 最新版のイメージ（lissy93/dashy:latest）を使用",
                  Inches(0.8), Inches(3), Inches(12), Inches(0.4),
                  font_size=18, color=TEXT_GRAY)
    
    # 課題3
    add_body_text(slide9, "課題3: ページ間リンクが動作しない",
                  Inches(0.5), Inches(3.7), Inches(12), Inches(0.5),
                  font_size=20, color=ACCENT_ORANGE)
    add_body_text(slide9, "→ YAMLのインデントミスを修正",
                  Inches(0.8), Inches(4.2), Inches(12), Inches(0.4),
                  font_size=18, color=TEXT_GRAY)
    
    # 課題4
    add_body_text(slide9, "課題4: 設定がコンテナ再起動で消える",
                  Inches(0.5), Inches(4.9), Inches(12), Inches(0.5),
                  font_size=20, color=ACCENT_ORANGE)
    add_body_text(slide9, "→ ホスト側フォルダをマウントして永続化",
                  Inches(0.8), Inches(5.4), Inches(12), Inches(0.4),
                  font_size=18, color=TEXT_GRAY)
    
    # ============================================
    # スライド10: 開発履歴
    # ============================================
    slide10 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide10, DARK_BG)
    
    add_title_text(slide10, "開発履歴",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    timeline = [
        "11/11  プロジェクト開始、方針決定",
        "11/18  Dashyについて理解、Docker環境構築",
        "11/25  ホームページ一覧作成完了",
        "12/02  ステータスチェック機能追加、各種AIまとめ",
        "12/09  複数ページ機能実装",
        "12/16  複数ページ調整・復習",
        "12/23  ページ調整、home.yml追加、時計機能実装",
        "01/20  発表資料作成、infra.yml調整"
    ]
    
    add_bullet_points(slide10, timeline, 
                      Inches(1), Inches(1.4), Inches(11), Inches(5.5),
                      font_size=22)
    
    # ============================================
    # スライド11: 今後の課題
    # ============================================
    slide11 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide11, DARK_BG)
    
    add_title_text(slide11, "今後の課題",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    future_tasks = [
        "statuschecksの安定化",
        "  - 強制終了の原因を特定し、安定動作する構成を確立",
        "",
        "ページ構成の最適化",
        "  - 授業、提出、AI、学内サービス、外部ツールで再分類",
        "",
        "一般ユーザ向けの改善",
        "  - 管理者向け機能を削除",
        "  - リンク先・説明文・注意事項を整備",
        "  - 学内限定・ログイン要否の表示統一"
    ]
    
    add_bullet_points(slide11, future_tasks,
                      Inches(0.8), Inches(1.3), Inches(11), Inches(5.5),
                      font_size=20)
    
    # ============================================
    # スライド12: まとめ
    # ============================================
    slide12 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide12, DARK_BG)
    
    add_title_text(slide12, "まとめ",
                   Inches(0.5), Inches(0.3), Inches(12.333), Inches(0.8),
                   font_size=40)
    
    add_body_text(slide12, "実装の狙い",
                  Inches(0.8), Inches(1.3), Inches(11), Inches(0.5),
                  font_size=24, color=ACCENT_COLOR)
    
    add_body_text(slide12, 
                  "DockerでDashyを動かし、一般ユーザが使う「サービス一覧」を、\n"
                  "設定が消えない形で保管しつつ、情報が増えても\n"
                  "複数ページで整理できる構成にした。",
                  Inches(0.8), Inches(1.9), Inches(11), Inches(1.5),
                  font_size=22, color=TEXT_WHITE)
    
    add_body_text(slide12, "成果",
                  Inches(0.8), Inches(3.8), Inches(11), Inches(0.5),
                  font_size=24, color=ACCENT_GREEN)
    
    add_bullet_points(slide12, [
        "知能情報コース向けのサービスダッシュボードを構築",
        "Docker + Dashyで再現性のある環境を実現",
        "複数ページ構成で情報を整理",
        "各種AI・授業資料・コースサービスへの導線を確保"
    ], Inches(0.8), Inches(4.3), Inches(11), Inches(2.5), font_size=20)
    
    # ============================================
    # スライド13: ご清聴ありがとうございました
    # ============================================
    slide13 = prs.slides.add_slide(blank_layout)
    set_slide_background(slide13, DARK_BG)
    
    add_title_text(slide13, "ご清聴ありがとうございました",
                   Inches(0.5), Inches(2.8), Inches(12.333), Inches(1),
                   font_size=48)
    
    add_body_text(slide13, "質問・ご意見をお待ちしております",
                  Inches(0.5), Inches(4.2), Inches(12.333), Inches(0.6),
                  font_size=24, color=TEXT_GRAY, align=PP_ALIGN.CENTER)
    
    # ファイル保存
    output_path = "/Users/nagase/dashy/user-data/presentation.pptx"
    prs.save(output_path)
    print(f"プレゼンテーションを保存しました: {output_path}")
    print(f"スライド数: {len(prs.slides)}")

if __name__ == "__main__":
    create_presentation()
