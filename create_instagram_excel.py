#!/usr/bin/env python3
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()
ws = wb.active
ws.title = "①投稿カテゴリー5本柱"

NAVY  = "1F4E79"
VOLT  = "AAFF00"
WHITE = "FFFFFF"
LGRAY = "F5F5F5"
DGRAY = "333333"
LBLUE = "D6E4F0"
GREEN = "E8F5E9"
YELL  = "FFF9C4"
PINK  = "FCE4EC"
PURP  = "F3E5F5"
ORNG  = "FFF3E0"

def fill(hex): return PatternFill("solid", fgColor=hex)
def font(bold=False, size=10, color="000000"): return Font(bold=bold, size=size, color=color, name="Meiryo")
def align(h="left", v="center", wrap=True): return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
def border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def cell(ws, row, col, val, bg=None, bold=False, size=10, color="000000", h="left", wrap=True):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font(bold=bold, size=size, color=color)
    c.alignment = align(h=h, wrap=wrap)
    c.border = border()
    if bg: c.fill = fill(bg)
    return c

# タイトル
ws.merge_cells("A1:H1")
c = ws["A1"]
c.value = "@hba_tokyo  Instagram 投稿カテゴリー5本柱 詳細展開"
c.font = Font(bold=True, size=15, color=WHITE, name="Meiryo")
c.fill = fill(NAVY)
c.alignment = align(h="center")
ws.row_dimensions[1].height = 36

ws.merge_cells("A2:H2")
c = ws["A2"]
c.value = "ブランドカラー：ブラック / ネイビー / チャコール × ヴォルトグリーン　|　販売：BASE × Instagram @hba_tokyo"
c.font = Font(italic=True, size=9, color=WHITE, name="Meiryo")
c.fill = fill("2E75B6")
c.alignment = align(h="center")
ws.row_dimensions[2].height = 18

# ヘッダー
headers = ["柱", "カテゴリー名", "投稿頻度", "フォーマット", "コンテンツ内容（詳細）", "キャプション方針", "ターゲット", "KPI"]
col_w   = [5,    20,             12,         18,             38,                       28,                16,          16]
ws.row_dimensions[3].height = 32
for i, (h, w) in enumerate(zip(headers, col_w), 1):
    c = ws.cell(row=3, column=i, value=h)
    c.font = font(bold=True, size=10, color=WHITE)
    c.fill = fill(NAVY)
    c.alignment = align(h="center")
    c.border = border()
    ws.column_dimensions[get_column_letter(i)].width = w

PILLARS = [
    {
        "no": "①", "name": "着用リポスト\n#hba_game",
        "freq": "週3〜4回\n（火・木・土・日）",
        "fmt": "フィード投稿\n（正方形 or 縦長）\nリール（短尺）",
        "detail": (
            "• フォロワーが投稿した着用写真・プレー動画をリポスト\n"
            "• ハーフタイムや試合後のロッカールーム写真\n"
            "• チームで揃えた集合写真\n"
            "• 練習中のアクション写真（ドリブル・シュート・DF）\n"
            "• 「今日の試合コーデ」スタイリング写真\n"
            "• 保護者撮影の子どものプレー動画（リール）"
        ),
        "caption": (
            "• 選手の名前・チーム名・学年を必ず記載\n"
            "• 「最高のプレーをありがとう🏀」など短く熱く\n"
            "• 購入URLはストーリーズのリンクへ誘導\n"
            "• 必ず #hba_game #hba_tokyo を付与"
        ),
        "target": "選手本人\n保護者\nチームメイト",
        "kpi": "UGC投稿数\nエンゲージメント率\nフォロワー増加数",
        "bg": GREEN,
    },
    {
        "no": "②", "name": "商品ビジュアル\n#hba_item",
        "freq": "週1〜2回\n（月・金）",
        "fmt": "フィード投稿\n（カルーセル推奨）\nリール（商品紹介）",
        "detail": (
            "• ブラック×ヴォルトグリーンの統一ビジュアル\n"
            "• 素材感・縫製ディテールのクローズアップ\n"
            "• 着用モデル（ミニバス・中学生世代）の全身コーデ\n"
            "• 前後ろ・サイドの360°カルーセル\n"
            "• サイズ感比較（140cm / 155cm / 165cmなど）\n"
            "• 洗濯・ケア方法の解説スライド（保護者向け）\n"
            "• 新作発売カウントダウンストーリーズ連動"
        ),
        "caption": (
            "• 商品スペック（素材・機能・価格）を簡潔に\n"
            "• 「BASEにて販売中 → プロフのリンクから」\n"
            "• 「先行フォロワー限定◯点のみ」で希少性演出\n"
            "• 価格は必ず記載（¥3,800〜）"
        ),
        "target": "購入検討中の\n選手・保護者",
        "kpi": "プロフィール\nリンククリック数\nBASE流入数",
        "bg": LBLUE,
    },
    {
        "no": "③", "name": "ミニバス情報\n#minibasket_info",
        "freq": "週2回\n（水・土）",
        "fmt": "フィード投稿\n（インフォグラフィック）\nストーリーズ（Q&A）",
        "detail": (
            "• 全国・都道府県大会の日程・結果シェア\n"
            "• JBAルール解説（ミニバス特有のルール：コート・3点etc.）\n"
            "• 練習ドリル紹介（ドリブル・パス・シュート）\n"
            "• 保護者向け：洗濯方法・ウェア選びのポイント\n"
            "• コーチ・保護者向け：大会申込・チーム登録情報\n"
            "• バスケ選手の栄養・成長期ケア情報\n"
            "• 「今週の一問一答」ストーリーズ（Q&A機能活用）"
        ),
        "caption": (
            "• 有益情報は保存率が上がる → 「保存しておいてね」\n"
            "• 「コーチ・保護者の方もぜひシェアを」\n"
            "• ブランドの宣伝は最小限。情報が主役\n"
            "• コメント欄で「あなたのチームは？」と質問"
        ),
        "target": "保護者（30〜40代）\nコーチ\nチーム関係者",
        "kpi": "保存数\nシェア数\nリーチ数",
        "bg": YELL,
    },
    {
        "no": "④", "name": "選手ストーリー\n#hba_player",
        "freq": "週1回\n（日曜）",
        "fmt": "フィード投稿\n（縦長・インタビュー風）\nリール（密着動画）",
        "detail": (
            "• 全国のミニバス・U15選手を毎週1名フィーチャー\n"
            "• DMで「掲載しませんか？」と声かけ募集\n"
            "• 掲載内容：名前・学年・ポジション・好きな選手・目標\n"
            "• 着用アイテムのコーデ紹介も合わせて掲載\n"
            "• 「#hba_player で投稿してくれたら掲載します」\n"
            "• 将来的にはプレー動画のリール版（本人許可制）\n"
            "• 保護者向け：「うちの子も載ってほしい」という動機づけ"
        ),
        "caption": (
            "• 「今週のH.B.A.プレイヤー ◯◯くん（◯年生）」\n"
            "• 本人の言葉（目標・バスケへの想い）を引用\n"
            "• 「次はあなたが選ばれるかも。#hba_player で投稿を」\n"
            "• 本人・チームメイト・保護者がシェアしたくなる内容"
        ),
        "target": "選手本人\n保護者\n同世代選手",
        "kpi": "#hba_player\nタグ投稿数\nシェア数・保存数",
        "bg": PINK,
    },
    {
        "no": "⑤", "name": "舞台裏・開発\n#hba_story",
        "freq": "月2回\n（第1・第3月曜）",
        "fmt": "フィード投稿\n（カルーセル）\nストーリーズ（連投）",
        "detail": (
            "• ブランド立ち上げの想い・創業ストーリー\n"
            "• 素材選びの過程（なぜこの素材を選んだか）\n"
            "• ヴォルトグリーン×ブラックのカラー採用理由\n"
            "• サイズ設計の工夫（120〜165cm専用設計の理由）\n"
            "• 商品ができるまで（企画→サンプル→完成）\n"
            "• 「失敗したサンプル」の正直公開 → 共感・信頼\n"
            "• 次のアイテムへのヒント・アンケート（投票機能）"
        ),
        "caption": (
            "• 「なぜジュニア専門にこだわるか」を毎回語る\n"
            "• 数字で語る（試作◯回目・素材◯種類試した等）\n"
            "• 「一緒にブランドを作ってください」参加型の語り\n"
            "• アンケート機能で「次どっちが欲しい？」"
        ),
        "target": "ブランドファン\n保護者（共感層）\n購入検討者",
        "kpi": "フォロワー定着率\nプロフィール閲覧数\nDM数",
        "bg": PURP,
    },
]

for r, p in enumerate(PILLARS, start=4):
    ws.row_dimensions[r].height = 110
    cell(ws, r, 1, p["no"],     bg=p["bg"], bold=True, size=14, h="center")
    cell(ws, r, 2, p["name"],   bg=p["bg"], bold=True, size=11)
    cell(ws, r, 3, p["freq"],   bg=p["bg"], size=9,  h="center")
    cell(ws, r, 4, p["fmt"],    bg=p["bg"], size=9,  h="center")
    cell(ws, r, 5, p["detail"], bg=p["bg"], size=9)
    cell(ws, r, 6, p["caption"],bg=p["bg"], size=9)
    cell(ws, r, 7, p["target"], bg=p["bg"], size=9,  h="center")
    cell(ws, r, 8, p["kpi"],    bg=p["bg"], size=9,  h="center")

# 注記
ws.row_dimensions[9].height = 18
ws.merge_cells("A9:H9")
c = ws["A9"]
c.value = "※ ①着用リポストが最重要。まず「着てもらう → 投稿してもらう → リポストする」のサイクルを回すことがフォロワー増加の最短ルート。"
c.font = Font(italic=True, size=8, color="666666", name="Meiryo")
c.alignment = align()

wb.save("/home/user/hba-research/hba_instagram_plan.xlsx")
print("Sheet1 done")
