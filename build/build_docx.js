/* 01_technical_spec.html → Word（SIer 標準体裁） */
const fs = require("fs");
const path = require("path");
const D = require("docx");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, PageOrientation,
  Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, TableOfContents,
  Header, Footer, PageNumber, PageBreak, Break, LevelFormat, convertMillimetersToTwip,
  VerticalAlign, TabStopType, TabStopPosition, ExternalHyperlink,
} = D;

const BASE = path.join(__dirname, "..");
const spec = JSON.parse(fs.readFileSync(path.join(BASE, "build/spec.json"), "utf8"));
const srcs = JSON.parse(fs.readFileSync(path.join(BASE, "build/sources.json"), "utf8")).sources;

const JP = { ascii: "Yu Gothic", eastAsia: "Yu Gothic", hAnsi: "Yu Gothic", cs: "Yu Gothic" };
const MONO = { ascii: "Consolas", eastAsia: "Yu Gothic", hAnsi: "Consolas", cs: "Consolas" };

const DOC_NO = "MDE-SPEC-2026-01";
const DOC_TITLE = "Microsoft Defender for Endpoint 技術仕様書";
const VERSION = "1.0";
const DATE = "2026-09-19";

/* ページ設定：A4 縦、左右 20mm・上下 25mm */
const PAGE = {
  size: { width: convertMillimetersToTwip(210), height: convertMillimetersToTwip(297) },
  margin: {
    top: convertMillimetersToTwip(25), bottom: convertMillimetersToTwip(22),
    left: convertMillimetersToTwip(20), right: convertMillimetersToTwip(20),
    header: convertMillimetersToTwip(12), footer: convertMillimetersToTwip(12),
  },
};
const CONTENT_W = convertMillimetersToTwip(170); // 210 - 20 - 20

const C = { head: "1F4E79", headText: "FFFFFF", grp: "DCE6F1", note: "EEF4FB", warn: "FFF8E6", line: "8EA9C1", alt: "F7F9FC" };

/* ---------- ラン生成 ---------- */
function mkRuns(runs, opt = {}) {
  const out = [];
  (runs || []).forEach((r) => {
    const parts = String(r.t).split(" ");
    parts.forEach((p, i) => {
      if (i > 0) out.push(new TextRun({ break: 1 }));
      if (!p) return;
      out.push(new TextRun({
        text: p,
        bold: !!r.b || !!opt.bold,
        font: r.c ? MONO : JP,
        size: opt.size || 21,
        color: opt.color,
        shading: r.c ? { type: ShadingType.CLEAR, color: "auto", fill: "F2F2F2" } : undefined,
      }));
    });
  });
  if (!out.length) out.push(new TextRun({ text: "", font: JP, size: opt.size || 21 }));
  return out;
}

function para(runs, opt = {}) {
  return new Paragraph({
    children: mkRuns(runs, opt),
    spacing: { before: opt.before === undefined ? 60 : opt.before, after: opt.after === undefined ? 100 : opt.after, line: 288, lineRule: "auto" },
    indent: opt.indent,
    alignment: opt.alignment,
  });
}

function bullet(runs, level = 0, opt = {}) {
  return new Paragraph({
    children: mkRuns(runs, opt),
    numbering: { reference: "ul", level },
    spacing: { before: 20, after: 40, line: 276, lineRule: "auto" },
  });
}
function numbered(runs, level = 0, opt = {}) {
  return new Paragraph({
    children: mkRuns(runs, opt),
    numbering: { reference: "ol", level },
    spacing: { before: 20, after: 40, line: 276, lineRule: "auto" },
  });
}

/* ---------- 表 ---------- */
const TBORDER = (color) => ({
  top: { style: BorderStyle.SINGLE, size: 4, color },
  bottom: { style: BorderStyle.SINGLE, size: 4, color },
  left: { style: BorderStyle.SINGLE, size: 4, color },
  right: { style: BorderStyle.SINGLE, size: 4, color },
});

function cell(runs, o = {}) {
  return new TableCell({
    width: { size: o.w, type: WidthType.DXA },
    columnSpan: o.span,
    shading: o.fill ? { type: ShadingType.CLEAR, color: "auto", fill: o.fill } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 40, bottom: 40, left: 80, right: 80 },
    children: [new Paragraph({
      children: mkRuns(runs, { size: 18, bold: o.bold, color: o.color }),
      spacing: { before: 20, after: 20, line: 240, lineRule: "auto" },
      alignment: o.align,
    })],
  });
}

function colWidths(t) {
  const n = t.ncol || 1;
  let w = (t.widths || []).slice(0, n).map((x) => x || 0);
  while (w.length < n) w.push(0);
  const px = w.reduce((a, b) => a + b, 0);
  if (px > 0) {
    // 指定が無い列へ残りを均等配分（px→DXA 換算は合計が CONTENT_W になるよう正規化）
    const blanks = w.filter((x) => !x).length;
    const knownDxa = w.map((x) => (x ? Math.round((x / 96) * 1440) : 0));
    let sum = knownDxa.reduce((a, b) => a + b, 0);
    let rest = CONTENT_W - sum;
    if (blanks) {
      const each = Math.max(700, Math.floor(rest / blanks));
      for (let i = 0; i < n; i++) if (!knownDxa[i]) knownDxa[i] = each;
    }
    sum = knownDxa.reduce((a, b) => a + b, 0);
    const k = CONTENT_W / sum;
    const out = knownDxa.map((x) => Math.floor(x * k));
    out[n - 1] += CONTENT_W - out.reduce((a, b) => a + b, 0);
    return out;
  }
  const each = Math.floor(CONTENT_W / n);
  const out = new Array(n).fill(each);
  out[n - 1] += CONTENT_W - each * n;
  return out;
}

function mkTable(t) {
  const widths = colWidths(t);
  const rows = [];
  (t.head || []).forEach((hr) => {
    rows.push(new TableRow({
      tableHeader: true,
      children: hr.map((c, i) => cell(c, { w: widths[i], fill: C.head, bold: true, color: C.headText, align: AlignmentType.CENTER })),
    }));
  });
  t.rows.forEach((r, ri) => {
    if (r.group) {
      rows.push(new TableRow({
        children: [cell(r.cells[0], { w: CONTENT_W, span: t.ncol, fill: C.grp, bold: true })],
      }));
    } else {
      const fill = ri % 2 === 1 ? C.alt : undefined;
      rows.push(new TableRow({
        children: r.cells.map((c, i) => cell(c, { w: widths[i], fill })),
      }));
    }
  });
  return new Table({
    columnWidths: widths,
    width: { size: CONTENT_W, type: WidthType.DXA },
    borders: TBORDER(C.line),
    rows,
  });
}

/* 注記・警告：1 セル表に背景色 */
function mkBox(b, kind) {
  const inner = [];
  b.blocks.forEach((x) => {
    if (x.type === "p") inner.push(para(x.runs, { before: 20, after: 40 }));
    else if (x.type === "ul") x.items.forEach((it) => inner.push(bullet(it)));
    else if (x.type === "ol") x.items.forEach((it) => inner.push(numbered(it)));
    else if (x.type === "table") { inner.push(mkTable(x)); inner.push(new Paragraph({ text: "", spacing: { after: 20 } })); }
  });
  if (!inner.length) inner.push(new Paragraph({ text: "" }));
  const label = kind === "warn" ? "【注意】" : "【補足】";
  inner.unshift(new Paragraph({
    children: [new TextRun({ text: label, bold: true, font: JP, size: 19, color: kind === "warn" ? "7A5A12" : "1F4E79" })],
    spacing: { before: 20, after: 40 },
  }));
  return new Table({
    columnWidths: [CONTENT_W],
    width: { size: CONTENT_W, type: WidthType.DXA },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: kind === "warn" ? "E0B95C" : "9DBBE0" },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: kind === "warn" ? "E0B95C" : "9DBBE0" },
      left: { style: BorderStyle.SINGLE, size: 18, color: kind === "warn" ? "E0B95C" : "2B6CB0" },
      right: { style: BorderStyle.SINGLE, size: 4, color: kind === "warn" ? "E0B95C" : "9DBBE0" },
    },
    rows: [new TableRow({
      children: [new TableCell({
        width: { size: CONTENT_W, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, color: "auto", fill: kind === "warn" ? C.warn : C.note },
        margins: { top: 80, bottom: 80, left: 140, right: 120 },
        children: inner,
      })],
    })],
  });
}

/* ---------- 表紙 ---------- */
function coverRow(k, v) {
  return new TableRow({
    children: [
      cell([{ t: k }], { w: 2400, fill: "F2F5F9", bold: true }),
      cell([{ t: v }], { w: 5600 }),
    ],
  });
}
function cover() {
  const out = [];
  out.push(new Paragraph({ text: "", spacing: { after: 1400 } }));
  out.push(new Paragraph({
    children: [new TextRun({ text: DOC_NO, font: JP, size: 22, color: "1F4E79", bold: true })],
    alignment: AlignmentType.CENTER, spacing: { after: 200 },
  }));
  out.push(new Paragraph({
    children: [new TextRun({ text: "Microsoft Defender for Endpoint", font: JP, size: 36, bold: true })],
    alignment: AlignmentType.CENTER, spacing: { after: 120 },
  }));
  out.push(new Paragraph({
    children: [new TextRun({ text: "技 術 仕 様 書", font: JP, size: 44, bold: true })],
    alignment: AlignmentType.CENTER, spacing: { after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: "1F4E79", space: 8 } },
  }));
  out.push(new Paragraph({
    children: [new TextRun({ text: "第 I 編（全 26 章）", font: JP, size: 24 })],
    alignment: AlignmentType.CENTER, spacing: { before: 200, after: 1200 },
  }));
  out.push(new Table({
    columnWidths: [2400, 5600],
    width: { size: 8000, type: WidthType.DXA },
    alignment: AlignmentType.CENTER,
    borders: TBORDER(C.line),
    rows: [
      coverRow("文書番号", DOC_NO),
      coverRow("版数", "第 " + VERSION + " 版"),
      coverRow("作成日", DATE),
      coverRow("最終更新日", DATE),
      coverRow("作成者", ""),
      coverRow("承認者", ""),
      coverRow("適用範囲", "Microsoft Defender for Endpoint Plan 1／Plan 2（商用クラウド）"),
      coverRow("関連文書", "MDE-PARAM-2026-01 パラメータシート／MDE-SRC-2026-01 出典一覧表"),
      coverRow("機密区分", "社外秘"),
    ],
  }));
  out.push(new Paragraph({ text: "", spacing: { after: 600 } }));
  out.push(new Paragraph({
    children: [new TextRun({
      text: "本書の記載はすべて Microsoft 公式ドキュメント（Microsoft Learn／参照日 2026-09-19）に基づく。数値・仕様は変更される可能性があるため、適用前に別冊 出典一覧表の URL で最新の記載を確認すること。",
      font: JP, size: 18, color: "44556A",
    })],
    alignment: AlignmentType.CENTER,
  }));
  out.push(new Paragraph({ children: [new PageBreak()] }));
  return out;
}

/* ---------- 改訂履歴 ---------- */
function history() {
  const w = [900, 1500, 1300, 4439, 1500];   // 合計 9639 = 本文幅
  const tot = w.reduce((a, b) => a + b, 0);
  const head = ["版数", "改訂日", "改訂者", "改訂内容", "承認"];
  const rows = [new TableRow({
    tableHeader: true,
    children: head.map((h, i) => cell([{ t: h }], { w: w[i], fill: C.head, bold: true, color: C.headText, align: AlignmentType.CENTER })),
  })];
  rows.push(new TableRow({
    children: [
      cell([{ t: "1.0" }], { w: w[0], align: AlignmentType.CENTER }),
      cell([{ t: DATE }], { w: w[1], align: AlignmentType.CENTER }),
      cell([{ t: "" }], { w: w[2] }),
      cell([{ t: "初版作成。Microsoft Learn 61 件の一次情報に基づき全 26 章を作成。" }], { w: w[3] }),
      cell([{ t: "" }], { w: w[4] }),
    ],
  }));
  for (let i = 0; i < 3; i++) {
    rows.push(new TableRow({ children: w.map((x) => cell([{ t: "" }], { w: x })) }));
  }
  return [
    new Paragraph({ text: "改訂履歴", heading: HeadingLevel.HEADING_1, spacing: { after: 200 } }),
    new Table({ columnWidths: w, width: { size: tot, type: WidthType.DXA }, borders: TBORDER(C.line), rows }),
    new Paragraph({ children: [new PageBreak()] }),
  ];
}

/* ---------- 目次 ---------- */
function toc() {
  return [
    new Paragraph({ text: "目次", heading: HeadingLevel.HEADING_1, spacing: { after: 200 } }),
    new Paragraph({
      children: [new TextRun({
        text: "※ 目次のページ番号は Word 上で［参考資料］→［目次の更新］（または F9）を実行すると反映される。",
        font: JP, size: 18, color: "44556A",
      })],
      spacing: { after: 240 },
    }),
    new TableOfContents("目次", { hyperlink: true, headingStyleRange: "1-3" }),
    new Paragraph({ children: [new PageBreak()] }),
  ];
}

/* ---------- 本文 ---------- */
function body() {
  const out = [];
  let chap = 0, tno = 0;
  spec.blocks.forEach((b, idx) => {
    switch (b.type) {
      case "h2": {
        chap = b.num || chap + 1; tno = 0;
        if (idx > 0) out.push(new Paragraph({ children: [new PageBreak()] }));
        out.push(new Paragraph({
          heading: HeadingLevel.HEADING_1,
          spacing: { before: 0, after: 220 },
          children: [new TextRun({ text: "第" + chap + "章　" + b.title, font: JP, size: 30, bold: true, color: "1F4E79" })],
          border: { bottom: { style: BorderStyle.SINGLE, size: 10, color: "1F4E79", space: 6 } },
        }));
        break;
      }
      case "h3":
        out.push(new Paragraph({
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 280, after: 120 },
          children: [new TextRun({ text: b.title, font: JP, size: 24, bold: true, color: "17405F" })],
        }));
        break;
      case "h4":
        out.push(new Paragraph({
          heading: HeadingLevel.HEADING_3,
          spacing: { before: 200, after: 100 },
          children: [new TextRun({ text: b.title, font: JP, size: 22, bold: true })],
        }));
        break;
      case "p":
        out.push(para(b.runs));
        break;
      case "ul":
        b.items.forEach((it) => out.push(bullet(it)));
        out.push(new Paragraph({ text: "", spacing: { after: 60 } }));
        break;
      case "ol":
        b.items.forEach((it) => out.push(numbered(it)));
        out.push(new Paragraph({ text: "", spacing: { after: 60 } }));
        break;
      case "table": {
        tno += 1;
        out.push(new Paragraph({
          children: [new TextRun({ text: "表 " + chap + "-" + tno, font: JP, size: 19, bold: true, color: "1F4E79" })],
          spacing: { before: 140, after: 60 },
          keepNext: true,
        }));
        out.push(mkTable(b));
        out.push(new Paragraph({ text: "", spacing: { after: 140 } }));
        break;
      }
      case "note":
      case "warn":
        out.push(mkBox(b, b.type));
        out.push(new Paragraph({ text: "", spacing: { after: 140 } }));
        break;
    }
  });
  return out;
}


/* ---------- 付録A 出典一覧 ---------- */
function appendix() {
  const out = [];
  out.push(new Paragraph({ children: [new PageBreak()] }));
  out.push(new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 0, after: 220 },
    children: [new TextRun({ text: "付録A　出典一覧", font: JP, size: 30, bold: true, color: "1F4E79" })],
    border: { bottom: { style: BorderStyle.SINGLE, size: 10, color: "1F4E79", space: 6 } },
  }));
  out.push(para([{ t: "本文中の（S-01）〜（S-61）は、下表の出典 ID に対応する。すべて Microsoft Learn の公式ドキュメントであり、2026-09-19 に本文を取得した。「文書更新日」は各ページの ms.date である。" }]));
  const w = [780, 3400, 1100, 4359];
  const head = ["出典ID", "原題（英語）", "文書更新日", "URL"];
  const rows = [new TableRow({
    tableHeader: true,
    children: head.map((h, i) => cell([{ t: h }], { w: w[i], fill: C.head, bold: true, color: C.headText, align: AlignmentType.CENTER })),
  })];
  let cat = "";
  srcs.forEach((s2, i) => {
    if (s2.cat && s2.cat !== cat) {
      cat = s2.cat;
      rows.push(new TableRow({ children: [cell([{ t: cat }], { w: CONTENT_W, span: 4, fill: C.grp, bold: true })] }));
    }
    rows.push(new TableRow({
      children: [
        cell([{ t: s2.id, c: true }], { w: w[0], align: AlignmentType.CENTER }),
        cell([{ t: s2.title }], { w: w[1] }),
        cell([{ t: s2.date }], { w: w[2], align: AlignmentType.CENTER }),
        cell([{ t: s2.url.replace("https://learn.microsoft.com", ""), c: true }], { w: w[3] }),
      ],
    }));
  });
  out.push(new Paragraph({
    children: [new TextRun({ text: "表 A-1", font: JP, size: 19, bold: true, color: "1F4E79" })],
    spacing: { before: 140, after: 60 }, keepNext: true,
  }));
  out.push(new Table({ columnWidths: w, width: { size: CONTENT_W, type: WidthType.DXA }, borders: TBORDER(C.line), rows }));
  out.push(new Paragraph({ text: "", spacing: { after: 140 } }));
  out.push(para([{ t: "URL はいずれも https://learn.microsoft.com を基点とする相対パスで示した。リンク切れの場合は Microsoft Learn 内で原題を検索すること。" }]));
  return out;
}

/* ---------- 組み立て ---------- */
const hdr = new Header({
  children: [new Paragraph({
    tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_W }],
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "8EA9C1", space: 4 } },
    children: [
      new TextRun({ text: DOC_NO, font: JP, size: 17, color: "44556A" }),
      new TextRun({ text: "\t" + DOC_TITLE + "　第 " + VERSION + " 版", font: JP, size: 17, color: "44556A" }),
    ],
  })],
});
const ftr = new Footer({
  children: [new Paragraph({
    alignment: AlignmentType.CENTER,
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: "8EA9C1", space: 4 } },
    children: [
      new TextRun({ text: "- ", font: JP, size: 17, color: "44556A" }),
      new TextRun({ children: [PageNumber.CURRENT], font: JP, size: 17, color: "44556A" }),
      new TextRun({ text: " / ", font: JP, size: 17, color: "44556A" }),
      new TextRun({ children: [PageNumber.TOTAL_PAGES], font: JP, size: 17, color: "44556A" }),
      new TextRun({ text: " -", font: JP, size: 17, color: "44556A" }),
    ],
  })],
});

const doc = new Document({
  features: { updateFields: true },
  creator: "導入推進担当",
  title: DOC_TITLE,
  description: DOC_NO + " 第" + VERSION + "版",
  styles: {
    default: {
      document: { run: { font: JP, size: 21, color: "16202C" }, paragraph: { spacing: { line: 288, lineRule: "auto" } } },
      heading1: { run: { font: JP, size: 30, bold: true, color: "1F4E79" }, paragraph: { spacing: { before: 240, after: 160 }, outlineLevel: 0 } },
      heading2: { run: { font: JP, size: 24, bold: true, color: "17405F" }, paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 1 } },
      heading3: { run: { font: JP, size: 22, bold: true, color: "16202C" }, paragraph: { spacing: { before: 200, after: 100 }, outlineLevel: 2 } },
    },
  },
  numbering: {
    config: [
      { reference: "ul", levels: [
        { level: 0, format: LevelFormat.BULLET, text: "●", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 460, hanging: 240 } }, run: { font: JP, size: 16 } } },
        { level: 1, format: LevelFormat.BULLET, text: "○", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 880, hanging: 240 } }, run: { font: JP, size: 16 } } },
      ] },
      { reference: "ol", levels: [
        { level: 0, format: LevelFormat.DECIMAL, text: "(%1)", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 560, hanging: 340 } } } },
      ] },
    ],
  },
  sections: [
    { properties: { page: PAGE, titlePage: false }, children: cover() },
    { properties: { page: PAGE }, headers: { default: hdr }, footers: { default: ftr },
      children: [].concat(history(), toc(), body(), appendix()) },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  const out = path.join(BASE, "MDE-SPEC-2026-01_技術仕様書.docx");
  fs.writeFileSync(out, buf);
  console.log("written:", out, (buf.length / 1024).toFixed(0) + " KB");
});
