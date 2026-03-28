#!/usr/bin/env python3
"""
日本ジュニア・ミニバス向けバスケアパレルブランド 競合比較表 Excel生成スクリプト
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

# ===========================
# Sheet 1: ブランド比較表（メイン）
# ===========================
ws1 = wb.active
ws1.title = "ブランド比較表"

# カラー定義
COLOR_HEADER_BG = "1F4E79"       # 濃紺
COLOR_HEADER_FONT = "FFFFFF"      # 白
COLOR_JP_BRAND_BG = "D6E4F0"     # 薄青（日本発ブランド）
COLOR_GLOBAL_BRAND_BG = "FFF2CC" # 薄黄（グローバルブランド）
COLOR_TEAM_ORDER_BG = "E2EFDA"   # 薄緑（チームオーダー専門）
COLOR_ROW_ALT = "F5F5F5"         # 交互行の薄グレー
COLOR_SECTION_BG = "2E75B6"      # セクションヘッダー
COLOR_HIGHLIGHT = "FF0000"        # 強調色（赤）
COLOR_ACCENT = "F4B942"           # アクセント（金）

def make_border(style="thin"):
    side = Side(style=style)
    return Border(left=side, right=side, top=side, bottom=side)

def header_style(cell, bg_color=COLOR_HEADER_BG, font_color=COLOR_HEADER_FONT,
                 bold=True, font_size=11, wrap=True, center=True):
    cell.font = Font(bold=bold, color=font_color, size=font_size, name="Meiryo")
    cell.fill = PatternFill(fill_type="solid", fgColor=bg_color)
    h_align = "center" if center else "left"
    cell.alignment = Alignment(horizontal=h_align, vertical="center",
                                wrap_text=wrap)
    cell.border = make_border()

def data_style(cell, bg_color=None, bold=False, font_size=10,
               wrap=True, center=False, font_color="000000"):
    cell.font = Font(bold=bold, color=font_color, size=font_size, name="Meiryo")
    if bg_color:
        cell.fill = PatternFill(fill_type="solid", fgColor=bg_color)
    h_align = "center" if center else "left"
    cell.alignment = Alignment(horizontal=h_align, vertical="center",
                                wrap_text=wrap)
    cell.border = make_border()

# ------ タイトル ------
ws1.merge_cells("A1:N1")
title_cell = ws1["A1"]
title_cell.value = "日本 ジュニア・ミニバスケットボール向け アパレルブランド 競合比較表"
title_cell.font = Font(bold=True, size=16, color="FFFFFF", name="Meiryo")
title_cell.fill = PatternFill(fill_type="solid", fgColor="1F4E79")
title_cell.alignment = Alignment(horizontal="center", vertical="center")

ws1.merge_cells("A2:N2")
subtitle = ws1["A2"]
subtitle.value = "調査日：2026年3月28日　　対象：U15・ミニバス向けバスケアパレルブランド（国内12ブランド）"
subtitle.font = Font(italic=True, size=10, color="FFFFFF", name="Meiryo")
subtitle.fill = PatternFill(fill_type="solid", fgColor="2E75B6")
subtitle.alignment = Alignment(horizontal="center", vertical="center")

ws1.row_dimensions[1].height = 36
ws1.row_dimensions[2].height = 22

# ------ 凡例 ------
ws1.merge_cells("A3:N3")
legend = ws1["A3"]
legend.value = "【色の凡例】  青：日本発バスケ専門ブランド   黄：グローバル大手ブランド   緑：チームオーダー専門ブランド"
legend.font = Font(size=9, color="333333", name="Meiryo")
legend.fill = PatternFill(fill_type="solid", fgColor="F0F0F0")
legend.alignment = Alignment(horizontal="left", vertical="center")
ws1.row_dimensions[3].height = 18

# ------ ヘッダー行 ------
headers = [
    "No.",
    "ブランド名",
    "ブランド種別",
    "発祥",
    "設立",
    "主な対象\n（年齢/サイズ）",
    "価格帯\n（Tシャツ目安）",
    "価格帯\n（パンツ目安）",
    "デザインの特徴",
    "販売チャネル",
    "自社EC",
    "Instagram\nフォロワー数",
    "SNS活用度",
    "特記事項"
]
ws1.row_dimensions[4].height = 40
for col, h in enumerate(headers, start=1):
    c = ws1.cell(row=4, column=col, value=h)
    header_style(c)

# ------ データ ------
brands_data = [
    # No, Name, Type, Country, Year, Target, Price_T, Price_P, Design, Channel, EC, Followers, SNS_Stars, Notes
    (
        1,
        "EGOZARU\n（エゴザル）⭐",
        "日本発バスケ専門",
        "日本（岡山）",
        "2015年",
        "キッズ〜大人\nジュニアサイズあり",
        "¥4,730〜\n¥5,500",
        "¥4,000〜\n¥6,000",
        "チンパンジーロゴ。国内生産（ジャパンクオリティ）。カラフルでグラフィック性が高い。Bリーグサプライブランド。",
        "自社EC / XEBIO / 楽天 / Yahoo! / バスケ専門店",
        "✅ egozaru.jp",
        "約83,000人\n（国内バスケ最大規模）",
        "★★★★★",
        "Bリーグ契約チーム数1位（アンダーアーマーと同率）。U15限定ストア運営（2025年4月終了）。チームオーダーシミュレーターあり。",
    ),
    (
        2,
        "AKTR\n（アクター）⭐",
        "日本発バスケ専門",
        "日本",
        "2010年",
        "キッズ〜大人\nKIDSライン専用",
        "¥3,000〜\n¥6,000",
        "¥4,000〜\n¥6,000",
        "バスケ×ストリートファッション融合。グラフィック性高い。TIGORA・BEAMSとのコラボラインあり。",
        "自社EC / フラッグシップ店（東京・大阪） / Kinetics / Yahoo!",
        "✅ aktr.jp",
        "約52,000人\n（公式）+約15,000人（Sports Supply）",
        "★★★★★",
        "TIGORA×AKTRコラボで低価格モデルも展開。フラッグシップ2店舗。ファッション系ユーザーに高人気。",
    ),
    (
        3,
        "IN THE PAINT\n（インザペイント）",
        "日本発バスケ専門",
        "日本（神戸）",
        "不明",
        "ミニバス〜大人\nジュニアサイズ充実",
        "¥3,249〜\n¥3,980",
        "¥4,540〜\n¥5,731",
        "シンプル＆クリーン。ブランドアイコン「レイアップマン」。除菌機能付き素材採用。",
        "自社EC / スポーツデポ・アルペン（ジュニア限定）/ XEBIO / &mall",
        "✅ store.inthepaint-official.jp",
        "約9,766人",
        "★★☆☆☆",
        "スポーツデポ・アルペンにジュニア限定ライン展開。新規登録10%OFFクーポンあり。",
    ),
    (
        4,
        "ballaholic\n（ボーラホリック）",
        "日本発バスケ×ストリート",
        "日本",
        "不明",
        "ジュニア〜大人\n（キッズ専用ライン限定的）",
        "¥4,000〜",
        "¥5,000〜",
        "ストリートカルチャーとバスケの融合。シンプルかつクール。asicsとのコラボが話題。",
        "自社EC / SLAM / SportsBOX / Yahoo!ショッピング",
        "✅ ballaholic.jp",
        "詳細不明",
        "★★★☆☆",
        "asics×ballaholicコラボ（バッシュ・アパレル）が人気。ストリート系バスケファンに強い。",
    ),
    (
        5,
        "TeamFive\n（チームファイブ）",
        "日本発チームウェア専門",
        "日本",
        "1986年",
        "ジュニア〜大人\n（部活・チーム向け）",
        "¥2,000〜",
        "¥2,000〜",
        "昇華プリントのフルカラーデザイン。BLACKBALL・B-GROWの3ブランド体制。",
        "自社EC / HI-FIVE / BUZZER BEATER / バスケ専門店",
        "✅ teamfive.shopselect.net",
        "約354人",
        "★☆☆☆☆",
        "30年以上の実績。部活ユニフォームとして定番。SNSは弱い。",
    ),
    (
        6,
        "BFIVE\n（ビーファイブ）",
        "日本発チームオーダー専門",
        "日本",
        "不明",
        "120サイズ〜5L\n（ミニバス対応）",
        "要見積もり\n（3Dシミュレーター）",
        "要見積もり",
        "50種類以上のテンプレート。3Dシミュレーターでオリジナルデザイン作成可能。JBA規定対応。",
        "公式サイト経由オーダーのみ",
        "✅ b-five.jp",
        "詳細不明",
        "不明",
        "年間40,000枚の作成実績。ミニバス120サイズ〜対応。男女混合チーム対応。",
    ),
    (
        7,
        "OFFLIMITS\n（オフリミッツ）",
        "日本発チームオーダー専門",
        "日本",
        "不明",
        "ミニバス〜一般\n（ジュニアサイズ対応）",
        "上下セット込み\n¥5,400〜",
        "上下セット込み",
        "40種類以上のテンプレート。Inside dry加工。ジュニア体型考慮サイズ。",
        "公式サイト経由オーダーのみ",
        "✅ offlimits-japan.com",
        "詳細不明",
        "不明",
        "全国8,000チーム以上の実績。業界最安値挑戦。納期約3週間。",
    ),
    (
        8,
        "TIGORA\n（ティゴラ）",
        "アルペングループPB",
        "日本（アルペン系）",
        "不明",
        "ジュニア（130〜160cm）\n〜大人",
        "¥1,500〜\n¥3,000",
        "¥2,000〜\n¥4,000",
        "スタイリッシュ＆スポーティ。AKTR×TIGORAコラボでデザイン性向上。BEAMS DESIGNコラボあり。",
        "アルペン・スポーツデポ実店舗 / 公式EC / Amazon / Yahoo!",
        "✅ store.alpen-group.jp",
        "（アルペン公式SNS内）",
        "★★☆☆☆",
        "アルペン・スポーツデポの店頭で最も入手しやすい低価格ブランド。AKTRとのコラボでデザイン性補完。",
    ),
    (
        9,
        "SPALDING\n（スポルディング）",
        "米国発老舗バスケブランド",
        "米国",
        "1876年",
        "キッズ〜大人\n（キッズライン専用ページあり）",
        "¥2,000〜\n¥5,000",
        "¥3,000〜\n¥6,000",
        "スポンジ・ボブ、ONE PIECEなどキャラコラボ多数。ポップでカラフルなデザイン。",
        "公式EC / BB KONG / XEBIO / バスケ専門店全般",
        "✅ spalding.co.jp",
        "約11,000人\n（@spalding_japan）",
        "★★★☆☆",
        "1876年創業のバスケ最古ブランド。キャラコラボで子どもに人気。",
    ),
    (
        10,
        "Nike\n（ナイキ）",
        "米国発グローバル大手",
        "米国",
        "1964年",
        "ベビー〜170cm\n（ジュニア376点以上）",
        "¥3,000〜\n¥5,000",
        "¥3,500〜\n¥7,000",
        "NBA選手シグネチャーモデル（ヤニス・ジャなど）。Dri-FITなど高機能素材。幅広いデザイン展開。",
        "公式EC / 直営店 / スポーツ量販店全般 / Amazon",
        "✅ nike.com/jp",
        "@nikejapan（多数）",
        "★★★★★",
        "国内最多のキッズバスケウェアラインナップ（376点以上）。NBA選手モデルで子どもに人気。",
    ),
    (
        11,
        "MIZUNO\n（ミズノ）",
        "日本発総合スポーツ大手",
        "日本",
        "1906年",
        "全年齢対応\n（ミニバス〜高校生）",
        "¥2,500〜\n¥4,500",
        "¥3,000〜\n¥5,500",
        "シンプル＆スポーティ。機能性重視（吸汗速乾・UVカット・ストレッチ）。ミニバス連盟推奨。",
        "公式EC / スポーツ量販店全般 / 直営店",
        "✅ jpn.mizuno.com",
        "@mizunojapan（国内大手として多数）",
        "★★★☆☆",
        "日本ミニバスケットボール連盟推奨ブランド。バスケスクール運営でジュニア接点確保。",
    ),
    (
        12,
        "&RSON\n（アンダーソン）",
        "日本発インフルエンサーD2C",
        "日本",
        "2024年頃",
        "Z世代バスケファン全般",
        "¥3,000〜\n¥8,000（推定）",
        "¥3,000〜\n¥8,000（推定）",
        "「バスケウェアをおしゃれに着こなす文化」コンセプト。ストリート×バスケ。",
        "公式EC / SPALDING公式サイト",
        "✅（一部）",
        "YouTube（ともやん）経由\n（Lazy Lie Crazy）",
        "★★★★☆",
        "YouTuber「ともやん」プロデュース。SPALDINGとのコラボでリーチ拡大中。新興D2Cの典型。",
    ),
]

# ブランド種別ごとの背景色
BRAND_BG = {
    "日本発バスケ専門": COLOR_JP_BRAND_BG,
    "日本発バスケ×ストリート": COLOR_JP_BRAND_BG,
    "日本発チームウェア専門": COLOR_TEAM_ORDER_BG,
    "日本発チームオーダー専門": COLOR_TEAM_ORDER_BG,
    "アルペングループPB": "E8F5E9",
    "米国発老舗バスケブランド": COLOR_GLOBAL_BRAND_BG,
    "米国発グローバル大手": COLOR_GLOBAL_BRAND_BG,
    "日本発総合スポーツ大手": "FFF8E1",
    "日本発インフルエンサーD2C": "FCE4EC",
}

for r_idx, row in enumerate(brands_data, start=5):
    ws1.row_dimensions[r_idx].height = 80
    brand_type = row[2]
    bg = BRAND_BG.get(brand_type, "FFFFFF")

    for col_idx, val in enumerate(row, start=1):
        c = ws1.cell(row=r_idx, column=col_idx, value=val)
        is_center = col_idx in (1, 4, 5, 11, 12, 13)
        bold = col_idx == 2
        data_style(c, bg_color=bg, bold=bold, center=is_center)

# ------ 列幅設定 ------
col_widths = {
    1: 5,    # No
    2: 18,   # ブランド名
    3: 20,   # 種別
    4: 12,   # 発祥
    5: 10,   # 設立
    6: 16,   # 対象
    7: 14,   # 価格T
    8: 14,   # 価格P
    9: 35,   # デザイン
    10: 35,  # チャネル
    11: 22,  # EC
    12: 20,  # フォロワー
    13: 12,  # SNS度
    14: 40,  # 特記
}
for col, width in col_widths.items():
    ws1.column_dimensions[get_column_letter(col)].width = width

# ------ 凡例行（末尾） ------
legend_row = len(brands_data) + 5
ws1.merge_cells(f"A{legend_row}:N{legend_row}")
leg = ws1[f"A{legend_row}"]
leg.value = "【注記】価格は参考値（2026年3月時点）。実際の価格はブランド公式サイト・各ECサイトにてご確認ください。"
leg.font = Font(italic=True, size=9, color="666666", name="Meiryo")
leg.alignment = Alignment(horizontal="left")

# ===========================
# Sheet 2: SNS・EC比較
# ===========================
ws2 = wb.create_sheet("SNS・EC比較")

ws2.merge_cells("A1:H1")
t2 = ws2["A1"]
t2.value = "SNS・EC展開比較"
t2.font = Font(bold=True, size=14, color="FFFFFF", name="Meiryo")
t2.fill = PatternFill(fill_type="solid", fgColor="1F4E79")
t2.alignment = Alignment(horizontal="center", vertical="center")
ws2.row_dimensions[1].height = 30

sns_headers = ["ブランド名", "自社EC URL", "Insta\nフォロワー", "Twitter/X", "YouTube", "大手モール\n(楽天・Yahoo等)", "実店舗", "D2C度"]
ws2.row_dimensions[2].height = 36
for col, h in enumerate(sns_headers, start=1):
    c = ws2.cell(row=2, column=col, value=h)
    header_style(c)

sns_data = [
    ("EGOZARU", "egozaru.jp", "約83,000人", "なし", "なし", "✅", "一部", "★★★★☆"),
    ("AKTR", "aktr.jp", "約52,000人（公式）\n約15,000人（店舗）", "なし", "なし", "✅", "✅（東京・大阪）", "★★★★☆"),
    ("IN THE PAINT", "store.inthepaint-official.jp", "約9,766人", "なし", "なし", "✅", "一部", "★★★☆☆"),
    ("ballaholic", "ballaholic.jp", "詳細不明", "なし", "なし", "✅", "なし", "★★★★☆"),
    ("TeamFive", "teamfive.shopselect.net", "約354人", "✅（@TF_BLACKBALL）", "なし", "✅", "なし", "★★★☆☆"),
    ("BFIVE", "b-five.jp", "詳細不明", "なし", "なし", "なし", "なし", "★★★★★"),
    ("OFFLIMITS", "offlimits-japan.com", "詳細不明", "なし", "なし", "なし", "なし", "★★★★★"),
    ("TIGORA", "store.alpen-group.jp", "（アルペン公式SNS）", "なし", "なし", "✅", "✅（アルペン系）", "★★☆☆☆"),
    ("SPALDING", "spalding.co.jp", "約11,000人", "なし", "なし", "✅", "✅", "★★★☆☆"),
    ("Nike", "nike.com/jp", "多数（国内全体）", "なし", "なし", "✅", "✅", "★★★☆☆"),
    ("MIZUNO", "jpn.mizuno.com", "多数（国内全体）", "なし", "なし", "✅", "✅", "★★★☆☆"),
    ("&RSON", "公式EC（一部）", "YouTube（ともやん）経由", "なし", "✅（ともやん ch.）", "一部", "なし", "★★★★★"),
]

for r_idx, row in enumerate(sns_data, start=3):
    ws2.row_dimensions[r_idx].height = 45
    for col_idx, val in enumerate(row, start=1):
        c = ws2.cell(row=r_idx, column=col_idx, value=val)
        is_center = col_idx in (3, 4, 5, 6, 7, 8)
        bg = "D6E4F0" if r_idx % 2 == 1 else "FFFFFF"
        data_style(c, bg_color=bg, center=is_center)

sns_col_widths = [18, 32, 22, 20, 20, 16, 18, 12]
for col, width in enumerate(sns_col_widths, start=1):
    ws2.column_dimensions[get_column_letter(col)].width = width

# ===========================
# Sheet 3: 価格帯ポジショニング
# ===========================
ws3 = wb.create_sheet("価格帯・ポジショニング")

ws3.merge_cells("A1:G1")
t3 = ws3["A1"]
t3.value = "価格帯・ポジショニング比較"
t3.font = Font(bold=True, size=14, color="FFFFFF", name="Meiryo")
t3.fill = PatternFill(fill_type="solid", fgColor="1F4E79")
t3.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 30

price_headers = ["ブランド名", "Tシャツ価格帯", "パンツ価格帯", "価格ポジション", "主なターゲット", "デザイン方向性", "競合優位性"]
ws3.row_dimensions[2].height = 36
for col, h in enumerate(price_headers, start=1):
    c = ws3.cell(row=2, column=col, value=h)
    header_style(c)

price_data = [
    ("EGOZARU", "¥4,730〜¥5,500", "¥4,000〜¥6,000", "中〜高価格帯", "バスケ本格志向\nジュニア〜大人", "グラフィック×スポーツ", "Bリーグ認知度・国内生産品質"),
    ("AKTR", "¥3,000〜¥6,000", "¥4,000〜¥6,000", "中〜高価格帯", "バスケ×ファッション層", "ストリート×バスケ", "ファッション性・フラッグシップ展開"),
    ("IN THE PAINT", "¥3,249〜¥3,980", "¥4,540〜¥5,731", "中価格帯", "ミニバス〜中学生", "シンプル＆クリーン", "シンプルさ・スポーツデポ限定ライン"),
    ("ballaholic", "¥4,000〜", "¥5,000〜", "中〜高価格帯", "ストリートバスケファン", "ストリート×バスケ", "asicsコラボ・カルチャー感"),
    ("TeamFive", "¥2,000〜", "¥2,000〜", "低〜中価格帯", "部活・チーム用途", "昇華プリント（フルカラー）", "30年実績・部活採用多数"),
    ("BFIVE", "チームオーダー制", "チームオーダー制", "要見積もり", "ミニバス・部活チーム", "カスタムデザイン", "3Dシミュレーター・JBA対応"),
    ("OFFLIMITS", "上下¥5,400〜（セット）", "上下セット込み", "低価格帯", "ミニバス・部活チーム", "カスタムデザイン", "業界最安値・全国8,000チーム実績"),
    ("TIGORA", "¥1,500〜¥3,000", "¥2,000〜¥4,000", "低価格帯", "コスパ重視の保護者・選手", "スタイリッシュ×機能", "アルペン系店頭で入手容易"),
    ("SPALDING", "¥2,000〜¥5,000", "¥3,000〜¥6,000", "中価格帯", "キャラコラボ好きな子ども", "ポップ×キャラコラボ", "ブランド認知度・キャラコラボ"),
    ("Nike", "¥3,000〜¥5,000", "¥3,500〜¥7,000", "中〜高価格帯", "バスケ志向の幅広い層", "NBA選手モデル×機能性", "NBA連動・圧倒的品揃え"),
    ("MIZUNO", "¥2,500〜¥4,500", "¥3,000〜¥5,500", "中価格帯", "ミニバス連盟推奨志向", "シンプル×機能性", "ミニバス連盟推奨・信頼感"),
    ("&RSON", "¥3,000〜¥8,000（推定）", "¥3,000〜¥8,000（推定）", "中価格帯", "Z世代バスケファン", "ストリート×おしゃれ", "インフルエンサー起点のコミュニティ"),
]

PRICE_BG = {
    "低価格帯": "E8F5E9",
    "低〜中価格帯": "E8F5E9",
    "中価格帯": "FFF9C4",
    "中〜高価格帯": "FFF2CC",
    "要見積もり": "F3E5F5",
}

for r_idx, row in enumerate(price_data, start=3):
    ws3.row_dimensions[r_idx].height = 50
    price_pos = row[3]
    bg = PRICE_BG.get(price_pos, "FFFFFF")
    for col_idx, val in enumerate(row, start=1):
        c = ws3.cell(row=r_idx, column=col_idx, value=val)
        is_center = col_idx in (2, 3, 4)
        data_style(c, bg_color=bg, center=is_center)

price_col_widths = [18, 18, 18, 14, 22, 22, 28]
for col, width in enumerate(price_col_widths, start=1):
    ws3.column_dimensions[get_column_letter(col)].width = width

# 凡例
leg_row = len(price_data) + 4
ws3.merge_cells(f"A{leg_row}:G{leg_row}")
leg3 = ws3[f"A{leg_row}"]
leg3.value = "【価格ポジション凡例】  低価格帯（緑）：〜¥3,000  中価格帯（黄）：¥3,000〜¥6,000  高価格帯（橙）：¥6,000〜  要見積もり（紫）：チームオーダー"
leg3.font = Font(italic=True, size=9, color="666666", name="Meiryo")

# ===========================
# 保存
# ===========================
output_path = "/home/user/hba-research/basketball_brands_comparison.xlsx"
wb.save(output_path)
print(f"Excel file saved: {output_path}")
