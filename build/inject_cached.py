# -*- coding: utf-8 -*-
"""openpyxl が書いた数式セルへ計算結果（キャッシュ値）を埋め込む。
本環境は LibreOffice 未導入かつ Excel COM が不安定なため、recalc の代替として
数式の評価結果を XML へ直接書き込む。数式そのものは保持されるため、
Excel で開いた時点で再計算され、値が変われば自動的に追従する。"""
import json, os, re, shutil, zipfile
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "MDE-PARAM-2026-01_パラメータシート.xlsx")
params = json.load(open(os.path.join(BASE, "build/params.json"), encoding="utf-8"))

# 期待値（COUNTIF の評価結果 = 区分ごとの行数、SUM = 総数）
counts = [len(g["rows"]) for g in params["groups"]]
values = {}
for i, n in enumerate(counts, start=2):
    values["C%d" % i] = n
values["C%d" % (len(counts) + 2)] = sum(counts)

wb = load_workbook(XLSX)
ws = wb["区分一覧"]
# 数式セルと期待値の対応を検証
for ref, v in values.items():
    f = ws[ref].value
    assert isinstance(f, str) and f.startswith("="), (ref, f)
print("formula cells:", len(values), "sum:", values["C%d" % (len(counts) + 2)])

tmp = XLSX + ".tmp"
zin = zipfile.ZipFile(XLSX, "r")
zout = zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED)
sheet_target = None
# 区分一覧シートの XML パスを特定
idx = wb.sheetnames.index("区分一覧") + 1
sheet_target = "xl/worksheets/sheet%d.xml" % idx

for item in zin.infolist():
    data = zin.read(item.filename)
    if item.filename == sheet_target:
        s = data.decode("utf-8")
        for ref, v in values.items():
            pat = re.compile(r'(<c r="%s"[^>]*>)(<f>[^<]*</f>)(<v>\s*</v>)?(</c>)' % ref)
            new, n = pat.subn(lambda m: m.group(1) + m.group(2) + "<v>%d</v>" % v + m.group(4), s)
            if n == 0:
                raise SystemExit("formula cell not found in XML: " + ref)
            s = new
        data = s.encode("utf-8")
    zout.writestr(item, data)
zin.close(); zout.close()
shutil.move(tmp, XLSX)

# 検証：数式とキャッシュ値の双方が読めること
wf = load_workbook(XLSX)["区分一覧"]
wv = load_workbook(XLSX, data_only=True)["区分一覧"]
ok = all(str(wf[r].value).startswith("=") and wv[r].value == v for r, v in values.items())
print("verify formulas+values:", ok)
print("sample:", wf["C2"].value, "->", wv["C2"].value,
      "|", wf["C23"].value, "->", wv["C23"].value)
