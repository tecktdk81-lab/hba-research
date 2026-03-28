#!/usr/bin/env python3
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# フォント登録
pdfmetrics.registerFont(TTFont("IPAGothic", "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf"))
pdfmetrics.registerFont(TTFont("IPAPGothic", "/usr/share/fonts/opentype/ipafont-gothic/ipagp.ttf"))

F = "IPAGothic"
FP = "IPAPGothic"

# カラー
DARK_NAVY = colors.HexColor("#1F4E79")
VOLT = colors.HexColor("#AAFF00")
CHARCOAL = colors.HexColor("#333333")
LIGHT_BLUE = colors.HexColor("#D6E4F0")
LIGHT_GRAY = colors.HexColor("#F5F5F5")
WHITE = colors.white
MID_GRAY = colors.HexColor("#666666")
VOLT_DARK = colors.HexColor("#88CC00")

W, H = A4

def style(name, font=F, size=10, leading=None, color=colors.black,
          bold=False, align="LEFT", space_before=0, space_after=4):
    return ParagraphStyle(
        name,
        fontName=font,
        fontSize=size,
        leading=leading or size * 1.5,
        textColor=color,
        alignment={"LEFT": 0, "CENTER": 1, "RIGHT": 2}.get(align, 0),
        spaceBefore=space_before,
        spaceAfter=space_after,
    )

S_TITLE      = style("title",    size=20, color=WHITE,      align="CENTER", leading=28)
S_SUBTITLE   = style("sub",      size=10, color=LIGHT_BLUE, align="CENTER", leading=16)
S_H1         = style("h1",       size=13, color=WHITE,      leading=20)
S_H2         = style("h2",       size=11, color=DARK_NAVY,  leading=18, space_before=6)
S_BODY       = style("body",     size=9,  color=CHARCOAL,   leading=15, space_after=3)
S_BODY_W     = style("body_w",   size=9,  color=WHITE,      leading=15)
S_SMALL      = style("small",    size=8,  color=MID_GRAY,   leading=13)
S_LABEL      = style("label",    size=8,  color=MID_GRAY,   leading=12)
S_BIG_NUM    = style("bignum",   size=28, color=VOLT_DARK,  align="CENTER", leading=32)
S_BIG_LABEL  = style("biglabel", size=8,  color=MID_GRAY,  align="CENTER", leading=12)
S_CENTER     = style("center",   size=9,  color=CHARCOAL,  align="CENTER", leading=14)
S_CAPTION    = style("caption",  size=7,  color=MID_GRAY,  leading=11, space_before=2)

doc = SimpleDocTemplate(
    "/home/user/hba-research/hba_strategy.pdf",
    pagesize=A4,
    leftMargin=16*mm, rightMargin=16*mm,
    topMargin=14*mm, bottomMargin=14*mm,
)

story = []
PW = W - 32*mm  # usable width


# ── ヘッダーカード ──────────────────────────────
header_data = [[
    Paragraph("H.B.A. Hi-Buzz Association", S_TITLE),
]]
header_t = Table(header_data, colWidths=[PW])
header_t.setStyle(TableStyle([
    ("BACKGROUND", (0,0), (-1,-1), DARK_NAVY),
    ("TOPPADDING",  (0,0), (-1,-1), 10),
    ("BOTTOMPADDING",(0,0),(-1,-1), 6),
    ("LEFTPADDING", (0,0), (-1,-1), 8),
    ("RIGHTPADDING",(0,0), (-1,-1), 8),
]))
story.append(header_t)

sub_data = [[Paragraph("ブランド差別化戦略レポート　|　2026年3月28日", S_SUBTITLE)]]
sub_t = Table(sub_data, colWidths=[PW])
sub_t.setStyle(TableStyle([
    ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#2E75B6")),
    ("TOPPADDING",    (0,0),(-1,-1), 5),
    ("BOTTOMPADDING", (0,0),(-1,-1), 5),
]))
story.append(sub_t)
story.append(Spacer(1, 6*mm))


# ── セクションヘッダー関数 ────────────────────────
def sec(title):
    t = Table([[Paragraph(f"  {title}", S_H1)]], colWidths=[PW])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0,0),(-1,-1), DARK_NAVY),
        ("TOPPADDING",    (0,0),(-1,-1), 6),
        ("BOTTOMPADDING", (0,0),(-1,-1), 6),
        ("LEFTPADDING",   (0,0),(-1,-1), 4),
    ]))
    story.append(t)
    story.append(Spacer(1, 3*mm))

def subsec(title):
    story.append(Paragraph(f"▌ {title}", S_H2))
    story.append(Spacer(1, 1*mm))


# ══════════════════════════════════
# 1. 発見した最大のチャンス
# ══════════════════════════════════
sec("1. 発見した最大のチャンス")

# チャンスボックス
chance_data = [[
    Paragraph(
        "EGOZARUのU15限定ストアが2025年4月に販売終了。\n"
        "「ジュニア専門」ポジションに空白が生まれている。\n"
        "今が旗を立てるタイミング。",
        style("chance", size=10, color=WHITE, leading=17)
    )
]]
chance_t = Table(chance_data, colWidths=[PW])
chance_t.setStyle(TableStyle([
    ("BACKGROUND", (0,0),(-1,-1), colors.HexColor("#C00000")),
    ("TOPPADDING",    (0,0),(-1,-1), 8),
    ("BOTTOMPADDING", (0,0),(-1,-1), 8),
    ("LEFTPADDING",   (0,0),(-1,-1), 10),
]))
story.append(chance_t)
story.append(Spacer(1, 4*mm))

# 競合の現状
subsec("競合の現状 vs H.B.A.の機会")
gap_rows = [
    ["競合の現状", "H.B.A.にとっての意味"],
    ["EGOZARUのU15限定ストア 2025年4月終了",       "ジュニア専門ポジションに空白"],
    ["EGOZARU・AKTRは全年齢向け（大人比率高）",      "ミニバス・U15に本気で向き合うブランドが不在"],
    ["SPALDING・MIZUNOは機能重視でかっこよさが弱い", "子どもが自分で選びたいデザインの余地あり"],
    ["チームオーダー系はユニフォーム専門",           "普段着・練習着でかっこいいアイテムが不足"],
    ["競合SNSは大人向け投稿が多い",                "ミニバス選手・保護者主役のコミュニティが存在しない"],
]
gap_t = Table(gap_rows, colWidths=[PW*0.48, PW*0.52])
gap_t.setStyle(TableStyle([
    ("BACKGROUND",    (0,0),(-1, 0), DARK_NAVY),
    ("TEXTCOLOR",     (0,0),(-1, 0), WHITE),
    ("FONTNAME",      (0,0),(-1,-1), F),
    ("FONTSIZE",      (0,0),(-1,-1), 8),
    ("LEADING",       (0,0),(-1,-1), 13),
    ("TOPPADDING",    (0,0),(-1,-1), 4),
    ("BOTTOMPADDING", (0,0),(-1,-1), 4),
    ("LEFTPADDING",   (0,0),(-1,-1), 5),
    ("BACKGROUND",    (0,2),(-1, 2), LIGHT_GRAY),
    ("BACKGROUND",    (0,4),(-1, 4), LIGHT_GRAY),
    ("GRID",          (0,0),(-1,-1), 0.4, colors.HexColor("#CCCCCC")),
    ("ALIGN",         (0,0),(-1,-1), "LEFT"),
    ("VALIGN",        (0,0),(-1,-1), "MIDDLE"),
]))
story.append(gap_t)
story.append(Spacer(1, 5*mm))


# ══════════════════════════════════
# 2. ポジショニング
# ══════════════════════════════════
sec("2. H.B.A.が狙うべきポジション")

pos_data = [[
    Paragraph(
        "【クール・大人っぽい】\n\n"
        "　　　　AKTR　　EGOZARU\n\n"
        "【大人向け】─────────────────【ミニバス・U15専門】\n\n"
        "　　MIZUNO　SPALDING　　★ H.B.A.（ここが空いている）\n\n"
        "【かわいい・機能重視】",
        style("pos", font=FP, size=9, color=CHARCOAL, leading=17, align="CENTER")
    )
]]
pos_t = Table(pos_data, colWidths=[PW])
pos_t.setStyle(TableStyle([
    ("BACKGROUND",    (0,0),(-1,-1), LIGHT_BLUE),
    ("TOPPADDING",    (0,0),(-1,-1), 8),
    ("BOTTOMPADDING", (0,0),(-1,-1), 8),
    ("LEFTPADDING",   (0,0),(-1,-1), 10),
    ("RIGHTPADDING",  (0,0),(-1,-1), 10),
    ("BOX",           (0,0),(-1,-1), 1, DARK_NAVY),
]))
story.append(pos_t)
story.append(Spacer(1, 3*mm))

story.append(Paragraph(
    "ミニバス・U15専門 × クール・ダークカラー という空白ゾーンをH.B.A.が独占する。",
    style("pos_note", size=9, color=DARK_NAVY, leading=14)
))
story.append(Spacer(1, 5*mm))


# ══════════════════════════════════
# 3. 5つの差別化ポイント
# ══════════════════════════════════
sec("3. 5つの差別化ポイント")

diff_rows = [
    ["#", "差別化軸", "H.B.A.の打ち手"],
    ["①", "専門性",       "ミニバス・U15しかやらないと宣言。120〜165cm専用サイズ展開"],
    ["②", "カラー独占",   "ブラック/ネイビー/チャコール × ヴォルトグリーンは競合ゼロ。全アイテムに統一"],
    ["③", "価格設計",     "Tシャツ¥3,800 / パンツ¥4,800。TIGORAより上・EGOZARUより下の「ちょうどいい」"],
    ["④", "D2C純粋型",    "BASE × Instaのみ。大手モールに出さず希少性・コミュニティ感を守る"],
    ["⑤", "コミュニティ", "選手着用リポスト・保護者向け情報・選手紹介。商品より「場所」になる"],
]
cw = [PW*0.06, PW*0.18, PW*0.76]
diff_t = Table(diff_rows, colWidths=cw)
diff_t.setStyle(TableStyle([
    ("BACKGROUND",    (0,0),(-1, 0), DARK_NAVY),
    ("TEXTCOLOR",     (0,0),(-1, 0), WHITE),
    ("FONTNAME",      (0,0),(-1,-1), F),
    ("FONTSIZE",      (0,0),(-1,-1), 8.5),
    ("LEADING",       (0,0),(-1,-1), 14),
    ("TOPPADDING",    (0,0),(-1,-1), 5),
    ("BOTTOMPADDING", (0,0),(-1,-1), 5),
    ("LEFTPADDING",   (0,0),(-1,-1), 5),
    ("ALIGN",         (0,0), (1,-1), "CENTER"),
    ("VALIGN",        (0,0),(-1,-1), "MIDDLE"),
    ("BACKGROUND",    (0,1),(-1, 1), colors.HexColor("#E8F5E9")),
    ("BACKGROUND",    (0,2),(-1, 2), LIGHT_GRAY),
    ("BACKGROUND",    (0,3),(-1, 3), colors.HexColor("#E8F5E9")),
    ("BACKGROUND",    (0,4),(-1, 4), LIGHT_GRAY),
    ("BACKGROUND",    (0,5),(-1, 5), colors.HexColor("#E8F5E9")),
    ("GRID",          (0,0),(-1,-1), 0.4, colors.HexColor("#CCCCCC")),
    # ①〜⑤ をヴォルトグリーンで強調
    ("TEXTCOLOR",     (0,1),(0,-1), VOLT_DARK),
    ("FONTNAME",      (0,1),(0,-1), F),
]))
story.append(diff_t)
story.append(Spacer(1, 5*mm))


# ══════════════════════════════════
# 4. 商品・価格ラインナップ
# ══════════════════════════════════
sec("4. 商品・価格ラインナップ（ローンチ3アイテム）")

# KPIカード（横3列）
kpi_data = [[
    Paragraph("¥3,800", S_BIG_NUM),
    Paragraph("¥4,800", S_BIG_NUM),
    Paragraph("¥1,500", S_BIG_NUM),
],[
    Paragraph("CORE Tシャツ", S_BIG_LABEL),
    Paragraph("CORE ショーツ", S_BIG_LABEL),
    Paragraph("LOGO ソックス", S_BIG_LABEL),
]]
kpi_t = Table(kpi_data, colWidths=[PW/3]*3)
kpi_t.setStyle(TableStyle([
    ("BACKGROUND",    (0,0),(-1,-1), LIGHT_BLUE),
    ("TOPPADDING",    (0,0),(-1, 0), 8),
    ("BOTTOMPADDING", (0,1),(-1,-1), 8),
    ("BOX",           (0,0),(-1,-1), 1, DARK_NAVY),
    ("LINEAFTER",     (0,0),(1,-1), 0.5, colors.HexColor("#AAAAAA")),
    ("ALIGN",         (0,0),(-1,-1), "CENTER"),
    ("VALIGN",        (0,0),(-1,-1), "MIDDLE"),
    ("FONTNAME",      (0,0),(-1,-1), F),
]))
story.append(kpi_t)
story.append(Spacer(1, 2*mm))

set_data = [[
    Paragraph("3点セット合計 ¥10,100　→　「1万円以内でフルコーデ」が保護者・選手に刺さる", S_CENTER)
]]
set_t = Table(set_data, colWidths=[PW])
set_t.setStyle(TableStyle([
    ("BACKGROUND",    (0,0),(-1,-1), DARK_NAVY),
    ("TEXTCOLOR",     (0,0),(-1,-1), WHITE),
    ("TOPPADDING",    (0,0),(-1,-1), 5),
    ("BOTTOMPADDING", (0,0),(-1,-1), 5),
    ("FONTNAME",      (0,0),(-1,-1), F),
    ("FONTSIZE",      (0,0),(-1,-1), 9),
]))
story.append(set_t)
story.append(Spacer(1, 3*mm))

# 価格ポジション
subsec("価格ポジション（競合比較）")
price_rows = [
    ["ブランド",     "Tシャツ価格帯",  "ポジション"],
    ["TIGORA",       "¥1,500〜¥3,000", "低価格帯　（量販店PB）"],
    ["IN THE PAINT", "¥3,249〜¥3,980", "中価格帯"],
    ["★ H.B.A.",    "¥3,800",          "中価格帯　← ここを狙う"],
    ["AKTR",         "¥3,000〜¥6,000", "中〜高価格帯"],
    ["EGOZARU",      "¥4,730〜¥5,500", "高価格帯　（Bリーグ認知）"],
]
price_t = Table(price_rows, colWidths=[PW*0.28, PW*0.28, PW*0.44])
price_t.setStyle(TableStyle([
    ("BACKGROUND",  (0,0),(-1, 0), DARK_NAVY),
    ("TEXTCOLOR",   (0,0),(-1, 0), WHITE),
    ("FONTNAME",    (0,0),(-1,-1), F),
    ("FONTSIZE",    (0,0),(-1,-1), 8.5),
    ("LEADING",     (0,0),(-1,-1), 13),
    ("TOPPADDING",  (0,0),(-1,-1), 4),
    ("BOTTOMPADDING",(0,0),(-1,-1), 4),
    ("LEFTPADDING", (0,0),(-1,-1), 5),
    ("BACKGROUND",  (0,4),(-1, 4), colors.HexColor("#FFF9C4")),
    ("TEXTCOLOR",   (0,4),(-1, 4), colors.HexColor("#C00000")),
    ("FONTNAME",    (0,4),(-1, 4), F),
    ("BACKGROUND",  (0,2),(-1, 2), LIGHT_GRAY),
    ("BACKGROUND",  (0,6),(-1, 6), LIGHT_GRAY),
    ("GRID",        (0,0),(-1,-1), 0.4, colors.HexColor("#CCCCCC")),
    ("VALIGN",      (0,0),(-1,-1), "MIDDLE"),
]))
story.append(price_t)
story.append(Spacer(1, 5*mm))


# ══════════════════════════════════
# 5. Instagram SNS戦略
# ══════════════════════════════════
sec("5. Instagram @hba_tokyo SNS戦略")

subsec("コンテンツ5本柱")
sns_rows = [
    ["柱", "内容",                              "頻度",    "目的"],
    ["①", "着用リポスト",                      "週3〜4回", "UGC拡散・購入後の承認欲求"],
    ["②", "商品ビジュアル",                    "週1〜2回", "ブラック×ヴォルトのブランド確立"],
    ["③", "ミニバス情報（大会・ルール・練習）", "週2回",   "保護者・選手にとって有益な情報源に"],
    ["④", "選手ストーリー #hba_player",         "週1回",   "「自分も取り上げられるかも」という参加意欲"],
    ["⑤", "舞台裏・開発ストーリー",            "月2回",   "ブランドへの信頼感・ファン化"],
]
sns_t = Table(sns_rows, colWidths=[PW*0.06, PW*0.35, PW*0.15, PW*0.44])
sns_t.setStyle(TableStyle([
    ("BACKGROUND",    (0,0),(-1, 0), DARK_NAVY),
    ("TEXTCOLOR",     (0,0),(-1, 0), WHITE),
    ("FONTNAME",      (0,0),(-1,-1), F),
    ("FONTSIZE",      (0,0),(-1,-1), 8),
    ("LEADING",       (0,0),(-1,-1), 13),
    ("TOPPADDING",    (0,0),(-1,-1), 4),
    ("BOTTOMPADDING", (0,0),(-1,-1), 4),
    ("LEFTPADDING",   (0,0),(-1,-1), 5),
    ("ALIGN",         (0,0),(0,-1),  "CENTER"),
    ("VALIGN",        (0,0),(-1,-1), "MIDDLE"),
    ("BACKGROUND",    (0,2),(-1, 2), LIGHT_GRAY),
    ("BACKGROUND",    (0,4),(-1, 4), LIGHT_GRAY),
    ("TEXTCOLOR",     (0,1),(0,-1), VOLT_DARK),
    ("GRID",          (0,0),(-1,-1), 0.4, colors.HexColor("#CCCCCC")),
]))
story.append(sns_t)
story.append(Spacer(1, 3*mm))

subsec("フォロワー数マイルストーン")
mile_rows = [
    ["フェーズ",         "目標",             "主な施策"],
    ["〜3ヶ月",         "500〜1,000人",     "着用者全員リポスト・ハッシュタグ投稿への積極コメント"],
    ["3〜6ヶ月",        "1,000〜3,000人",   "選手紹介コンテンツ・地域ミニバスチームへの直接DM"],
    ["6〜12ヶ月",       "3,000〜8,000人",   "チームオーダー実績の発信・UGCの量産"],
    ["1年後（目標）",   "8,000〜15,000人",  "IN THE PAINT（9,766人）を超えてジュニア特化No.1に"],
]
mile_t = Table(mile_rows, colWidths=[PW*0.2, PW*0.22, PW*0.58])
mile_t.setStyle(TableStyle([
    ("BACKGROUND",    (0,0),(-1, 0), DARK_NAVY),
    ("TEXTCOLOR",     (0,0),(-1, 0), WHITE),
    ("FONTNAME",      (0,0),(-1,-1), F),
    ("FONTSIZE",      (0,0),(-1,-1), 8),
    ("LEADING",       (0,0),(-1,-1), 13),
    ("TOPPADDING",    (0,0),(-1,-1), 4),
    ("BOTTOMPADDING", (0,0),(-1,-1), 4),
    ("LEFTPADDING",   (0,0),(-1,-1), 5),
    ("ALIGN",         (0,0),(-1, 0), "CENTER"),
    ("VALIGN",        (0,0),(-1,-1), "MIDDLE"),
    ("BACKGROUND",    (0,2),(-1, 2), LIGHT_GRAY),
    ("BACKGROUND",    (0,4),(-1, 4), colors.HexColor("#FFF9C4")),
    ("GRID",          (0,0),(-1,-1), 0.4, colors.HexColor("#CCCCCC")),
]))
story.append(mile_t)
story.append(Spacer(1, 5*mm))


# ══════════════════════════════════
# 6. まとめ：H.B.A.の勝ち筋
# ══════════════════════════════════
sec("6. まとめ：H.B.A.の勝ち筋")

sum_rows = [
    ["戦略",           "一言まとめ"],
    ["ポジション",     "ミニバス・U15専門 × クール・ダークカラーの唯一無二ゾーン"],
    ["価格",           "¥3,800（T）/ ¥4,800（パンツ）/ ¥1,500（ソックス）── 「少し頑張れば買える」中価格帯"],
    ["商品",           "絞って深く。3アイテムから始め、コアを作ってから拡張する"],
    ["D2C",            "BASE × Instagram の垂直統合。モール依存せず顧客と直接つながる"],
    ["SNS",            "商品アカウントではなくコミュニティハブ。UGCを育てて口コミを増やす"],
    ["差別化色",       "ブラック×ヴォルトグリーンを競合が取る前に自分のものにする"],
]
sum_t = Table(sum_rows, colWidths=[PW*0.2, PW*0.8])
sum_t.setStyle(TableStyle([
    ("BACKGROUND",    (0,0),(-1, 0), DARK_NAVY),
    ("TEXTCOLOR",     (0,0),(-1, 0), WHITE),
    ("FONTNAME",      (0,0),(-1,-1), F),
    ("FONTSIZE",      (0,0),(-1,-1), 8.5),
    ("LEADING",       (0,0),(-1,-1), 14),
    ("TOPPADDING",    (0,0),(-1,-1), 5),
    ("BOTTOMPADDING", (0,0),(-1,-1), 5),
    ("LEFTPADDING",   (0,0),(-1,-1), 5),
    ("VALIGN",        (0,0),(-1,-1), "MIDDLE"),
    ("BACKGROUND",    (0,2),(-1, 2), LIGHT_GRAY),
    ("BACKGROUND",    (0,4),(-1, 4), LIGHT_GRAY),
    ("BACKGROUND",    (0,6),(-1, 6), LIGHT_GRAY),
    ("GRID",          (0,0),(-1,-1), 0.4, colors.HexColor("#CCCCCC")),
]))
story.append(sum_t)
story.append(Spacer(1, 4*mm))

# ラストメッセージ
final_data = [[
    Paragraph(
        "EGOZARUがU15限定ストアを終了した今こそ、\n"
        "「ジュニア専門」の旗を最初に立てたブランドが市場を取れる。\n"
        "H.B.A.にはそのチャンスがある。",
        style("final", size=10, color=WHITE, leading=18, align="CENTER")
    )
]]
final_t = Table(final_data, colWidths=[PW])
final_t.setStyle(TableStyle([
    ("BACKGROUND",    (0,0),(-1,-1), DARK_NAVY),
    ("TOPPADDING",    (0,0),(-1,-1), 10),
    ("BOTTOMPADDING", (0,0),(-1,-1), 10),
    ("LEFTPADDING",   (0,0),(-1,-1), 12),
    ("RIGHTPADDING",  (0,0),(-1,-1), 12),
]))
story.append(final_t)
story.append(Spacer(1, 3*mm))
story.append(Paragraph(
    "本資料は競合リサーチレポート（2026年3月）をもとに作成。市場状況は変動するため定期的なリサーチ更新を推奨します。",
    S_CAPTION
))

doc.build(story)
print("PDF saved: hba_strategy.pdf")
