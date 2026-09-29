# -*- coding: utf-8 -*-
"""01_technical_spec.html / 02_parameter_sheet.html / 03_source_list.html を
Word・Excel 生成用の JSON 中間形式へ変換する。"""
import json, re, os
from bs4 import BeautifulSoup, NavigableString, Tag

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "build")
os.makedirs(OUT, exist_ok=True)


def runs_from(el):
    """インライン要素を {t, b(old), c(ode)} のラン列へ。"""
    out = []

    def walk(node, bold=False, code=False):
        if isinstance(node, NavigableString):
            s = str(node)
            s = s.replace("\n", " ")
            s = re.sub(r"[ \t]+", " ", s)
            if s:
                out.append({"t": s, "b": bold, "c": code})
            return
        if not isinstance(node, Tag):
            return
        name = node.name
        if name == "br":
            out.append({"t": " ", "b": bold, "c": code})
            return
        nb = bold or name in ("strong", "b")
        nc = code or name == "code"
        if name == "span" and "tag" in (node.get("class") or []):
            txt = node.get_text(" ", strip=True)
            if txt:
                out.append({"t": "〔" + txt + "〕", "b": True, "c": False})
            return
        for ch in node.children:
            walk(ch, nb, nc)

    for ch in el.children:
        walk(ch)
    # 連続する同種ランを結合
    merged = []
    for r in out:
        if merged and merged[-1]["b"] == r["b"] and merged[-1]["c"] == r["c"]:
            merged[-1]["t"] += r["t"]
        else:
            merged.append(dict(r))
    merged = [r for r in merged if r["t"].strip() or " " in r["t"]]
    return merged


def parse_table(tbl):
    head, rows, spans = [], [], []
    thead = tbl.find("thead")
    if thead:
        for tr in thead.find_all("tr"):
            head.append([runs_from(th) for th in tr.find_all(["th", "td"])])
    body = tbl.find("tbody") or tbl
    for tr in body.find_all("tr", recursive=False):
        cells = tr.find_all(["td", "th"], recursive=False)
        if not cells:
            continue
        is_group = "grp" in (tr.get("class") or [])
        colspan = int(cells[0].get("colspan") or 1)
        rows.append({
            "cells": [runs_from(c) for c in cells],
            "group": is_group or colspan > 1,
            "colspan": colspan,
        })
    ncol = 0
    if head:
        ncol = len(head[0])
    else:
        for r in rows:
            if not r["group"]:
                ncol = max(ncol, len(r["cells"]))
    widths = []
    if head:
        for th in (thead.find_all("tr")[0].find_all(["th", "td"])):
            st = th.get("style") or ""
            m = re.search(r"width:(\d+)px", st)
            widths.append(int(m.group(1)) if m else 0)
    return {"type": "table", "head": head, "rows": rows, "ncol": ncol, "widths": widths}


def parse_flow(container, into):
    for el in container.children:
        if not isinstance(el, Tag):
            continue
        n = el.name
        cls = el.get("class") or []
        if n == "p":
            r = runs_from(el)
            if r:
                into.append({"type": "p", "runs": r})
        elif n in ("ul", "ol"):
            items = [runs_from(li) for li in el.find_all("li", recursive=False)]
            into.append({"type": n, "items": items})
        elif n == "table":
            into.append(parse_table(el))
        elif n == "div" and ("note" in cls or "warn" in cls):
            sub = []
            parse_flow(el, sub)
            into.append({"type": "warn" if "warn" in cls else "note", "blocks": sub})
        elif n == "div" and "tbl-wrap" in cls:
            parse_flow(el, into)
        elif n in ("h3", "h4"):
            into.append({"type": n, "title": el.get_text(" ", strip=True)})


def parse_spec():
    html = open(os.path.join(BASE, "01_technical_spec.html"), encoding="utf-8").read()
    soup = BeautifulSoup(html, "html.parser")
    doc = soup.find("div", class_="doc")
    blocks = []
    for el in doc.children:
        if not isinstance(el, Tag):
            continue
        cls = el.get("class") or []
        if el.name == "nav" or "docmeta" in cls or "toc" in cls or el.name == "footer":
            continue
        if el.name == "h2":
            t = el.get_text(" ", strip=True)
            m = re.match(r"^第(\d+)章[　 ]*(.*)$", t)
            blocks.append({"type": "h2", "num": int(m.group(1)) if m else None,
                           "title": m.group(2) if m else t})
        elif el.name in ("h3", "h4"):
            blocks.append({"type": el.name, "title": el.get_text(" ", strip=True)})
        elif el.name == "p":
            r = runs_from(el)
            if r:
                blocks.append({"type": "p", "runs": r})
        elif el.name in ("ul", "ol"):
            blocks.append({"type": el.name,
                           "items": [runs_from(li) for li in el.find_all("li", recursive=False)]})
        elif el.name == "table":
            blocks.append(parse_table(el))
        elif el.name == "div" and ("note" in cls or "warn" in cls):
            sub = []
            parse_flow(el, sub)
            blocks.append({"type": "warn" if "warn" in cls else "note", "blocks": sub})
        elif el.name == "div" and "tbl-wrap" in cls:
            parse_flow(el, blocks)
    return {"blocks": blocks}


def parse_params():
    html = open(os.path.join(BASE, "02_parameter_sheet.html"), encoding="utf-8").read()
    soup = BeautifulSoup(html, "html.parser")
    groups, cur = [], None
    for tr in soup.find("table", id="ps").find("tbody").find_all("tr"):
        if "grp" in (tr.get("class") or []):
            label = tr.get_text(" ", strip=True)
            code, rest = label.split("｜", 1)
            name = re.sub(r"（\d+\s*件）$", "", rest).strip()
            cur = {"code": code.strip(), "name": name, "rows": []}
            groups.append(cur)
        else:
            tds = tr.find_all("td")
            def txt(i):
                s = tds[i].get_text(" ", strip=True)
                return re.sub(r"\s+", " ", s)
            cur["rows"].append({
                "id": txt(0), "name": txt(1), "default": txt(2), "range": txt(3),
                "unit": txt(4), "scope": txt(5), "src": txt(6),
                "bold": bool(tds[3].find("strong") or tds[1].find("strong")),
            })
    return {"groups": groups}


def parse_sources():
    html = open(os.path.join(BASE, "03_source_list.html"), encoding="utf-8").read()
    soup = BeautifulSoup(html, "html.parser")
    tbl = soup.find_all("table", class_="tbl")[0]
    out, cat = [], ""
    for tr in tbl.find("tbody").find_all("tr"):
        if "grp" in (tr.get("class") or []):
            cat = tr.get_text(" ", strip=True)
            continue
        tds = tr.find_all("td")
        a = tds[3].find("a")
        cell = tds[3].get_text("\n", strip=True).split("\n")
        out.append({
            "cat": cat,
            "id": tds[0].get_text(strip=True),
            "title": tds[1].get_text(" ", strip=True),
            "date": tds[2].get_text(strip=True),
            "url": a["href"] if a else "",
            "ref": cell[-1] if len(cell) > 1 else "",
        })
    return {"sources": out}


if __name__ == "__main__":
    spec = parse_spec()
    params = parse_params()
    srcs = parse_sources()
    json.dump(spec, open(os.path.join(OUT, "spec.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    json.dump(params, open(os.path.join(OUT, "params.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    json.dump(srcs, open(os.path.join(OUT, "sources.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    from collections import Counter
    c = Counter(b["type"] for b in spec["blocks"])
    print("spec blocks:", dict(c))
    print("chapters:", sum(1 for b in spec["blocks"] if b["type"] == "h2"))
    print("param groups:", len(params["groups"]),
          "rows:", sum(len(g["rows"]) for g in params["groups"]))
    print("sources:", len(srcs["sources"]))
