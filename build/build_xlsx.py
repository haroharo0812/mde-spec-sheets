# -*- coding: utf-8 -*-
"""02_parameter_sheet.html → Excel（SIer 標準のパラメータシート体裁）"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
params = json.load(open(os.path.join(BASE, "build/params.json"), encoding="utf-8"))
sources = json.load(open(os.path.join(BASE, "build/sources.json"), encoding="utf-8"))

DOC_NO, VERSION, DATE = "MDE-PARAM-2026-01", "1.0", "2026-09-19"
FONT = "Yu Gothic"
NAVY, LIGHT, GRP, INPUT, ALT = "1F4E79", "F2F5F9", "DCE6F1", "FFF2CC", "F7F9FC"

f_base = Font(name=FONT, size=9)
f_bold = Font(name=FONT, size=9, bold=True)
f_head = Font(name=FONT, size=9, bold=True, color="FFFFFF")
f_title = Font(name=FONT, size=18, bold=True, color=NAVY)
f_sub = Font(name=FONT, size=11, bold=True, color=NAVY)
f_note = Font(name=FONT, size=9, color="44556A")
f_mono = Font(name="Consolas", size=9)

fill_head = PatternFill("solid", fgColor=NAVY)
fill_grp = PatternFill("solid", fgColor=GRP)
fill_lite = PatternFill("solid", fgColor=LIGHT)
fill_in = PatternFill("solid", fgColor=INPUT)

thin = Side(style="thin", color="8EA9C1")
bd = Border(left=thin, right=thin, top=thin, bottom=thin)

wrap_top = Alignment(vertical="top", wrap_text=True)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left_top = Alignment(horizontal="left", vertical="top", wrap_text=True)

wb = Workbook()

# =========================================================== 表紙
ws = wb.active
ws.title = "表紙"
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 2
ws.column_dimensions["B"].width = 22
for c in "CDEFGH":
    ws.column_dimensions[c].width = 16

ws["B2"] = "Microsoft Defender for Endpoint"
ws["B2"].font = Font(name=FONT, size=14, bold=True, color="44556A")
ws["B3"] = "パラメータシート"
ws["B3"].font = f_title
ws["B4"] = "第 II 編（21 区分・607 パラメータ）"
ws["B4"].font = Font(name=FONT, size=11, color="44556A")

meta = [
    ("文書番号", DOC_NO),
    ("版数", "第 %s 版" % VERSION),
    ("作成日", DATE),
    ("適用範囲", "Microsoft Defender for Endpoint Plan 1／Plan 2（商用クラウド）"),
    ("関連文書", "MDE-SPEC-2026-01 技術仕様書／MDE-SRC-2026-01 出典一覧表"),
    ("出典", "Microsoft 公式ドキュメント 61 件（すべて Microsoft Learn／参照日 2026-09-19）"),
    ("機密区分", "社外秘"),
    ("作成者", ""),
    ("承認者", ""),
]
r = 6
for k, v in meta:
    ws.cell(r, 2, k).font = f_bold
    ws.cell(r, 2).fill = fill_lite
    ws.cell(r, 2).border = bd
    ws.cell(r, 2).alignment = Alignment(vertical="center")
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
    c = ws.cell(r, 3, v)
    c.font = f_base
    c.alignment = Alignment(vertical="center", wrap_text=True)
    for cc in range(3, 9):
        ws.cell(r, cc).border = bd
    ws.row_dimensions[r].height = 18
    r += 1

r += 1
ws.cell(r, 2, "シート構成").font = f_sub
r += 1
for name, desc in [
    ("区分一覧", "21 区分の一覧と収録件数（件数は［パラメータ一覧］を COUNTIF で集計）"),
    ("パラメータ一覧", "全 607 パラメータ。オートフィルター・ウィンドウ枠固定つき"),
    ("出典一覧", "Microsoft Learn 61 件。URL はハイパーリンク"),
]:
    ws.cell(r, 2, name).font = f_bold
    ws.cell(r, 2).border = bd
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
    ws.cell(r, 3, desc).font = f_base
    ws.cell(r, 3).alignment = left_top
    for cc in range(3, 9):
        ws.cell(r, cc).border = bd
    r += 1

r += 1
ws.cell(r, 2, "記入要領").font = f_sub
r += 1
ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
ws.cell(r, 2, "［パラメータ一覧］の橙色セル（J 列 設計値／K 列 採否／L 列 備考）が記入欄。"
              "A〜I 列は公式ドキュメントからの転記であり、変更しないこと。").font = f_note
ws.cell(r, 2).alignment = left_top
ws.row_dimensions[r].height = 28
r += 2

ws.cell(r, 2, "記入例").font = f_bold
r += 1
ex_head = ["区分", "ID", "パラメータ", "既定値", "設定可能範囲・上限", "設計値", "採否", "備考"]
for i, h in enumerate(ex_head):
    c = ws.cell(r, 2 + i, h)
    c.font = f_head
    c.fill = fill_head
    c.border = bd
    c.alignment = center
ws.row_dimensions[r].height = 16
r += 1
ex = ["CLP", "CLP-012", "拡張クラウドチェックの追加時間", "0", "0〜50 秒", "50", "採用",
      "合計 60 秒。全社標準として Intune のウイルス対策ポリシーで適用"]
for i, v in enumerate(ex):
    c = ws.cell(r, 2 + i, v)
    c.font = f_base
    c.border = bd
    c.alignment = left_top
    if i >= 5:
        c.fill = fill_in
ws.row_dimensions[r].height = 30

r += 2
ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
ws.cell(r, 2, "記載内容はすべて Microsoft 公式ドキュメント（Microsoft Learn／参照日 2026-09-19）に基づく。"
              "数値・仕様は変更される可能性があるため、適用前に［出典一覧］の URL で最新の記載を確認すること。"
              "公式の記載を確認できなかった項目は技術仕様書 第26章 26.5 に「未確認事項」として列挙している。").font = f_note
ws.cell(r, 2).alignment = left_top
ws.row_dimensions[r].height = 40

# =========================================================== 区分一覧
ws2 = wb.create_sheet("区分一覧")
ws2.sheet_view.showGridLines = False
head2 = ["区分", "区分名", "収録件数", "主な収録内容"]
widths2 = [8, 38, 10, 92]
for i, (h, w) in enumerate(zip(head2, widths2), start=1):
    ws2.column_dimensions[get_column_letter(i)].width = w
    c = ws2.cell(1, i, h)
    c.font = f_head
    c.fill = fill_head
    c.border = bd
    c.alignment = center
ws2.row_dimensions[1].height = 20

GRP_DESC = {
 "LIC": "Plan 1／Plan 2 の機能差、サーバープラン、DVM アドオン、1 ユーザー 5 台、Defender for Servers P2 の 500 MB／日 特典",
 "OSS": "Windows／Server／macOS 直近 3 版／Linux 全ディストリビューション／モバイルの登録シナリオ、IPv4 必須",
 "DAT": "180 日／30 日／6 か月、DVM インベントリの 7 日・31 日、地理 7 か所、UAE の BCDR 制約",
 "NET": "合理化ドメイン、必須 KB とバージョン、サービスタグ 2 種、補助 URL 群",
 "ONB": "ローカルスクリプト 10 台、オフボード 7 日失効、DDT のキー・有効期限・終了コード、レジストリ設定",
 "SRV": "統合ソリューションの構成、必須 SSU／LCU、ForceDefenderPassiveMode、OS アップグレードの制約",
 "NGP": "3 状態の決定マトリクス、パッシブモードの機能可否 12 項目、EDR ブロックモードの要件",
 "CLP": "ブロックレベル 5 段階、10 秒＋最大 50 秒、ScanAvgCPULoadFactor 50、各スキャン設定の既定値",
 "EXC": "ワイルドカード 6 個、環境変数の解決先、コンテキスト除外の AND／OR、隠蔽設定",
 "ASR": "18 ルールの GUID と依存関係、5 モードのコード、警告 24 時間と管理者承認、除外の効き方",
 "NPW": "ブラウザー別の適用条件、QUIC／ECH の無効化、優先順位、WCF 5 カテゴリと 2 時間遅延",
 "DCA": "バージョン別の機能追加、リムーバブルメディアの定義、CFA 5 モードと既定保護フォルダー",
 "TMP": "固定される 11 設定、プラットフォーム別モード、4 時間／8 時間／24 時間、管理方法別の要件",
 "EDR": "集約レポート 1 時間・7 日、カスタムデータ収集 75,000 イベント、高度な機能の既定値",
 "AIR": "2026-09-01 の提供形態変更、5 つの自動化レベル、保留 7 日、10 台の承認閾値",
 "RSP": "分離 7 日自動解除・3 日再試行、封じ込め 100 台・5 分、選択的応答、ライブ応答 50／5／30 分／3 GB",
 "AHT": "30 日／100,000 行／10 分／64 MB／15 分サイクル、150 アラート、頻度別ルックバック",
 "IOC": "15,000 件上限、種別別アクション、CIDR 非対応、CSV 500 件／バッチ",
 "DVM": "標準／基本スキャン、3 週間・50 KB、プロトコル対応表、認証済みスキャンの非推奨化",
 "MGT": "デバイスグループ 2,000・10 行、タグ 200 文字・1 日 1 回、URBAC、API 100/分・1,500/時",
 "XPF": "適用レベルの既定値（macOS＝real_time、Linux＝passive）、スキャン履歴 90 日／10,000 件、更新間隔 8 時間",
}
r = 2
for g in params["groups"]:
    ws2.cell(r, 1, g["code"]).font = f_bold
    ws2.cell(r, 2, g["name"]).font = f_base
    ws2.cell(r, 3, '=COUNTIF(パラメータ一覧!$A:$A,$A%d)' % r).font = f_base
    ws2.cell(r, 4, GRP_DESC.get(g["code"], "")).font = f_base
    for c in range(1, 5):
        cell = ws2.cell(r, c)
        cell.border = bd
        cell.alignment = center if c in (1, 3) else left_top
        if r % 2 == 1:
            cell.fill = PatternFill("solid", fgColor=ALT)
    r += 1
ws2.cell(r, 1, "合計").font = f_bold
ws2.cell(r, 1).alignment = center
ws2.cell(r, 2, "").border = bd
ws2.cell(r, 3, "=SUM(C2:C%d)" % (r - 1)).font = f_bold
ws2.cell(r, 3).alignment = center
for c in range(1, 5):
    ws2.cell(r, c).border = bd
    ws2.cell(r, c).fill = fill_grp
ws2.freeze_panes = "A2"

# =========================================================== パラメータ一覧
ws3 = wb.create_sheet("パラメータ一覧")
ws3.sheet_view.showGridLines = False
head3 = ["区分", "区分名", "ID", "パラメータ", "既定値", "設定可能範囲・上限",
         "単位", "適用スコープ", "出典ID", "設計値", "採否", "備考"]
widths3 = [6, 24, 10, 34, 16, 68, 7, 12, 11, 20, 8, 28]
for i, (h, w) in enumerate(zip(head3, widths3), start=1):
    ws3.column_dimensions[get_column_letter(i)].width = w
    c = ws3.cell(1, i, h)
    c.font = f_head
    c.fill = fill_head
    c.border = bd
    c.alignment = center
ws3.row_dimensions[1].height = 26

r = 2
for g in params["groups"]:
    for row in g["rows"]:
        vals = [g["code"], g["name"], row["id"], row["name"], row["default"],
                row["range"], row["unit"], row["scope"], row["src"], None, None, None]
        for i, v in enumerate(vals, start=1):
            c = ws3.cell(r, i, v)
            c.border = bd
            c.font = f_mono if i in (3, 9) else f_base
            c.alignment = center if i in (1, 3, 7, 9, 11) else left_top
            if i >= 10:
                c.fill = fill_in
            elif r % 2 == 1:
                c.fill = PatternFill("solid", fgColor=ALT)
        if row.get("bold"):
            ws3.cell(r, 4).font = f_bold
        r += 1
last = r - 1
ws3.auto_filter.ref = "A1:L%d" % last
ws3.freeze_panes = "D2"

dv = DataValidation(type="list", formula1='"採用,不採用,保留,対象外,確認中"', allow_blank=True)
dv.error = "一覧から選択してください。"
dv.errorTitle = "入力値が不正です"
ws3.add_data_validation(dv)
dv.add("K2:K%d" % last)

ws3.cell(1, 10).comment = Comment("設計値の記入欄。空欄は「未検討」を意味する。", "MDE-PARAM-2026-01", height=70, width=220)
ws3.cell(1, 11).comment = Comment("採用／不採用／保留／対象外／確認中 から選択。", "MDE-PARAM-2026-01", height=70, width=220)
ws3.cell(1, 12).comment = Comment("判断根拠、適用対象、実施時期などを記入。", "MDE-PARAM-2026-01", height=70, width=220)

ws3.print_title_rows = "1:1"
ws3.page_setup.orientation = "landscape"
ws3.page_setup.fitToWidth = 1
ws3.page_setup.fitToHeight = 0
ws3.sheet_properties.pageSetUpPr.fitToPage = True

# =========================================================== 出典一覧
ws4 = wb.create_sheet("出典一覧")
ws4.sheet_view.showGridLines = False
head4 = ["出典ID", "分類", "原題（英語）", "文書更新日", "URL", "主な参照箇所"]
widths4 = [9, 26, 62, 13, 74, 40]
for i, (h, w) in enumerate(zip(head4, widths4), start=1):
    ws4.column_dimensions[get_column_letter(i)].width = w
    c = ws4.cell(1, i, h)
    c.font = f_head
    c.fill = fill_head
    c.border = bd
    c.alignment = center
ws4.row_dimensions[1].height = 22

r = 2
for s in sources["sources"]:
    ws4.cell(r, 1, s["id"]).font = f_mono
    ws4.cell(r, 2, s["cat"]).font = f_base
    ws4.cell(r, 3, s["title"]).font = f_base
    ws4.cell(r, 4, s["date"]).font = f_base
    c = ws4.cell(r, 5, s["url"])
    if s["url"]:
        c.hyperlink = s["url"]
        c.font = Font(name=FONT, size=9, color="0563C1", underline="single")
    else:
        c.font = f_base
    ws4.cell(r, 6, s["ref"]).font = f_base
    for i in range(1, 7):
        cell = ws4.cell(r, i)
        cell.border = bd
        cell.alignment = center if i in (1, 4) else left_top
        if r % 2 == 1:
            cell.fill = PatternFill("solid", fgColor=ALT)
    r += 1
ws4.auto_filter.ref = "A1:F%d" % (r - 1)
ws4.freeze_panes = "A2"

for sh in wb.worksheets:
    sh.sheet_properties.tabColor = NAVY

out = os.path.join(BASE, "MDE-PARAM-2026-01_パラメータシート.xlsx")
wb.save(out)
print("written:", out)
print("rows:", last - 1, "sources:", r - 2)
