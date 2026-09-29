# -*- coding: utf-8 -*-
"""生成した docx / xlsx の構造検証（Office 非依存）"""
import json, os, re, zipfile
from xml.etree import ElementTree as ET
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCX = os.path.join(BASE, "MDE-SPEC-2026-01_技術仕様書.docx")
XLSX = os.path.join(BASE, "MDE-PARAM-2026-01_パラメータシート.xlsx")
spec = json.load(open(os.path.join(BASE, "build/spec.json"), encoding="utf-8"))
params = json.load(open(os.path.join(BASE, "build/params.json"), encoding="utf-8"))
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

fail = []
def chk(cond, msg):
    print(("  OK   " if cond else "  NG   ") + msg)
    if not cond:
        fail.append(msg)

print("== DOCX ==")
z = zipfile.ZipFile(DOCX)
names = z.namelist()
# 1. すべての XML パートが整形式
badxml = []
for n in names:
    if n.endswith(".xml") or n.endswith(".rels"):
        try:
            ET.fromstring(z.read(n))
        except Exception as e:
            badxml.append((n, str(e)))
chk(not badxml, "全 %d XML パートが整形式 %s" % (len([n for n in names if n.endswith(('.xml', '.rels'))]), badxml[:2]))

need = ["word/document.xml", "word/styles.xml", "word/numbering.xml", "word/settings.xml",
        "[Content_Types].xml", "docProps/core.xml"]
chk(all(n in names for n in need), "必須パートが揃っている")
chk(any(n.startswith("word/header") for n in names), "ヘッダーパートあり")
chk(any(n.startswith("word/footer") for n in names), "フッターパートあり")

doc = ET.fromstring(z.read("word/document.xml"))
body = doc.find(W + "body")
paras = body.findall(".//" + W + "p")
tbls = body.findall(".//" + W + "tbl")
print("  情報  段落 %d / 表 %d" % (len(paras), len(tbls)))

# 2. 見出し（アウトラインレベル 0）が 26 章 + 改訂履歴 + 目次
def ptext(p):
    return "".join(t.text or "" for t in p.iter(W + "t"))
h1 = [ptext(p) for p in paras
      if p.find(W + "pPr/" + W + "pStyle") is not None
      and p.find(W + "pPr/" + W + "pStyle").get(W + "val") in ("Heading1",)]
chaps = [t for t in h1 if t.startswith("第") and "章" in t]
chk(len(chaps) == 26, "第1章〜第26章の見出しが 26 個（実測 %d）" % len(chaps))
chk("改訂履歴" in h1 and "目次" in h1, "改訂履歴・目次の見出しあり")
src_chaps = [b["title"] for b in spec["blocks"] if b["type"] == "h2"]
chk(all(src_chaps[i] in chaps[i] for i in range(26)), "章タイトルが HTML と一致")

h2n = sum(1 for p in paras if p.find(W + "pPr/" + W + "pStyle") is not None
          and p.find(W + "pPr/" + W + "pStyle").get(W + "val") == "Heading2")
h3n = sum(1 for p in paras if p.find(W + "pPr/" + W + "pStyle") is not None
          and p.find(W + "pPr/" + W + "pStyle").get(W + "val") == "Heading3")
chk(h2n == sum(1 for b in spec["blocks"] if b["type"] == "h3"),
    "節見出し（h3）%d 個が一致" % h2n)
chk(h3n == sum(1 for b in spec["blocks"] if b["type"] == "h4"),
    "項見出し（h4）%d 個が一致" % h3n)

# 3. 表数：本文表 + 注記内の表 + 表紙 + 改訂履歴 + 注記/警告のボックス
n_body_tbl = sum(1 for b in spec["blocks"] if b["type"] == "table")
n_box = sum(1 for b in spec["blocks"] if b["type"] in ("note", "warn"))
n_box_tbl = sum(1 for b in spec["blocks"] if b["type"] in ("note", "warn")
                for x in b["blocks"] if x["type"] == "table")
expect_tbl = n_body_tbl + n_box + n_box_tbl + 3   # +表紙 +改訂履歴 +付録A
chk(len(tbls) == expect_tbl,
    "表の総数 %d（本文 %d＋注記枠 %d＋枠内表 %d＋表紙/改訂履歴/付録A 3）" % (len(tbls), n_body_tbl, n_box, n_box_tbl))

# 4. 目次フィールドと updateFields
xml = z.read("word/document.xml").decode("utf-8")
chk("TOC \\o" in xml or "TOC \\h" in xml or "TOC " in xml, "目次フィールド（TOC）あり")
st = z.read("word/settings.xml").decode("utf-8")
chk("updateFields" in st, "開いた時に目次を更新する設定（updateFields）あり")

# 5. 表番号キャプション
caps = re.findall(r"表 (\d+)-(\d+)", xml)
chk(len(caps) == n_body_tbl, "表番号キャプション %d 個（本文表 %d）" % (len(caps), n_body_tbl))
chk("付録A" in allt_hdr if False else "付録A" in xml, "付録A 出典一覧あり")

# 6. ページ設定（A4 縦）
sect = body.findall(".//" + W + "sectPr")
sz = [s.find(W + "pgSz") for s in sect if s.find(W + "pgSz") is not None]
chk(all(abs(int(s.get(W + "w")) - 11906) <= 2 and abs(int(s.get(W + "h")) - 16838) <= 2
        and s.get(W + "orient") in (None, "portrait") for s in sz),
    "全 %d セクションが A4 縦（%s twip）" % (len(sz), sz[0].get(W + "w") + "x" + sz[0].get(W + "h")))

# 7. 本文テキストの取りこぼしチェック（主要キーワード）
allt = "".join(t.text or "" for t in doc.iter(W + "t"))
kw = ["2026 年 9 月 1 日", "15,000", "ForceDefenderPassiveMode", "75,000",
      "制御された構成", "Amazon Linux 2", "100,000 行", "ScanAvgCPULoadFactor"]
missing = [k for k in kw if k not in allt]
chk(not missing, "主要キーワードが本文に存在（欠落 %s）" % missing)
chk(len(allt) > 84000, "本文テキスト量 %d 文字（HTML 本文 84,839 文字＋表紙・目次等）" % len(allt))

# 8. フォント指定
chk(allt.count("　") >= 0 and 'w:eastAsia="Yu Gothic"' in xml, "日本語フォント（eastAsia=Yu Gothic）指定あり")

print("== XLSX ==")
wb = load_workbook(XLSX)
chk(wb.sheetnames == ["表紙", "区分一覧", "パラメータ一覧", "出典一覧"],
    "シート構成 %s" % wb.sheetnames)
ws = wb["パラメータ一覧"]
chk(ws.max_row == 608, "パラメータ一覧の行数 %d（見出し 1＋データ 607）" % ws.max_row)
chk(ws.max_column == 12, "列数 %d" % ws.max_column)
head = [ws.cell(1, i).value for i in range(1, 13)]
chk(head == ["区分", "区分名", "ID", "パラメータ", "既定値", "設定可能範囲・上限",
             "単位", "適用スコープ", "出典ID", "設計値", "採否", "備考"], "見出し行 %s" % head)
chk(ws.freeze_panes == "D2", "ウィンドウ枠固定 %s" % ws.freeze_panes)
chk(ws.auto_filter.ref == "A1:L608", "オートフィルター %s" % ws.auto_filter.ref)
chk(len(ws.data_validations.dataValidation) == 1, "採否列の入力規則あり")
ids = [ws.cell(r, 3).value for r in range(2, 609)]
src_ids = [row["id"] for g in params["groups"] for row in g["rows"]]
chk(ids == src_ids, "ID 607 件が HTML と完全一致")
vals = [ws.cell(r, 6).value for r in range(2, 609)]
src_vals = [row["range"] for g in params["groups"] for row in g["rows"]]
chk(vals == src_vals, "「設定可能範囲・上限」607 件が一致")
chk(all(ws.cell(r, c).value is None for r in range(2, 609) for c in (10, 11, 12)),
    "記入欄（設計値・採否・備考）は空欄")

wv = load_workbook(XLSX, data_only=True)["区分一覧"]
chk(wv["C23"].value == 607, "区分一覧の合計 = %s" % wv["C23"].value)
chk(str(wb["区分一覧"]["C2"].value).startswith("="), "件数は数式（COUNTIF）で保持")

ws4 = wb["出典一覧"]
chk(ws4.max_row == 62, "出典一覧 %d 行（見出し 1＋61 件）" % ws4.max_row)
links = sum(1 for r in range(2, 63) if ws4.cell(r, 5).hyperlink is not None)
chk(links == 61, "URL ハイパーリンク %d 件" % links)

print("\n" + ("すべて合格" if not fail else "NG %d 件: %s" % (len(fail), fail)))
