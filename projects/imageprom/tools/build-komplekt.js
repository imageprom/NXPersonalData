const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, ExternalHyperlink, AlignmentType, UnderlineType,
  Table, TableRow, TableCell, WidthType, BorderStyle, VerticalAlign, ImageRun, ShadingType, Footer,
  PageNumber, PageOrientation } = require("docx");
const ORANGE="EB6400", DARKGRAY="504E53", GRAY="808080", GRAY2="737078", PEACH="FBF1E9", LINKBLUE="0563C1", LINE="CCCCCC";
const MONO="Courier New", BODY_FONT="Calibri";
const PAGE_W=11906, PAGE_H=16838, MARGIN=1100, MARGIN_TB=1000;  // A4, landscape set below
const CONTENT_W = PAGE_H - MARGIN*2; // landscape width 16838
const FS = Number(process.env.FS || 22); // half-points
const MONOFS = FS - 2;
// --- inline markdown -> runs
function runs(md, base = {}) {
  const out = [];
  const re = /\*\*(.+?)\*\*|\[([^\]]+)\]\(([^)]+)\)|`([^`]+)`|\*([^*]+)\*/g;
  let last = 0, m;
  const tie = (t) => t.replace(/(^|[\s(«])(ч|ст|п|пп|прил)\. /g, "$1$2.\u00A0").replace(/№ /g, "№\u00A0").replace(/(\d)-ФЗ/g, "$1\u2011ФЗ");
  const push = (t, o = {}) => { if (t) out.push(new TextRun({ text: tie(t), size: FS, ...base, ...o })); };
  while ((m = re.exec(md))) {
    push(md.slice(last, m.index));
    if (m[1] !== undefined) {
      // bold may contain a link-free text only
      push(m[1], { bold: true });
    } else if (m[2] !== undefined) {
      out.push(new ExternalHyperlink({ link: m[3].replace(/ /g, "%20"), children: [new TextRun({ text: m[2], size: FS, color: LINKBLUE, underline: { type: UnderlineType.SINGLE } })] }));
    } else if (m[4] !== undefined) {
      out.push(new TextRun({ text: m[4], font: MONO, size: MONOFS }));
    } else if (m[5] !== undefined) push(m[5], { italics: true });
    last = re.lastIndex;
  }
  push(md.slice(last));
  return out;
}
function cellParas(md, base) {
  return md.split("<br>").map((part) => new Paragraph({ children: runs(part.trim(), base), spacing: { after: 80 } }));
}
const W = [500, 1700, 2600, 2100, 2200, 1900, 3338];
const SUM = W.reduce((a, b) => a + b, 0);
const border = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const borders = { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border };
const margins = { top: 120, bottom: 120, left: 150, right: 150 };
const lines = fs.readFileSync("table4.md", "utf-8").split("\n").filter((l) => l.startsWith("|") && !l.startsWith("|---"));
const split = (l) => l.slice(1, l.lastIndexOf("|")).split(" | ").map((s) => s.trim());
const head = split(lines[0]);
const rows = [new TableRow({ tableHeader: true, cantSplit: true, children: head.map((h, i) => new TableCell({
  width: { size: W[i], type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill: ORANGE }, verticalAlign: VerticalAlign.CENTER, margins,
  children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: h, bold: true, color: "FFFFFF", size: FS })], spacing: { after: 40 } })] })) })];
let stripe = false;
for (const l of lines.slice(1)) {
  const g = l.match(/^\| \*\*(.+?)\*\*(.*?)\|+\s*$/);
  if (g && l.includes("||||")) {
    const rest = g[2].trim();
    rows.push(new TableRow({ cantSplit: true, children: [new TableCell({ width: { size: SUM, type: WidthType.DXA }, columnSpan: 7, verticalAlign: VerticalAlign.CENTER, margins,
      children: [new Paragraph({ keepNext: true, spacing: { after: 40 }, children: [new TextRun({ text: g[1], bold: true, color: DARKGRAY, size: FS }), ...(rest ? [new TextRun({ text: " " + rest, italics: true, color: GRAY2, size: FS })] : [])] })] })] }));
    stripe = false; continue;
  }
  const c = split(l);
  const fill = stripe ? { type: ShadingType.CLEAR, fill: PEACH } : undefined;
  rows.push(new TableRow({ children: c.map((t, i) => new TableCell({ width: { size: W[i], type: WidthType.DXA }, shading: fill, margins,
    children: cellParas(t, i === 0 || i === 1 ? { bold: true } : {}) })) }));
  stripe = !stripe;
}
const table = new Table({ width: { size: SUM, type: WidthType.DXA }, columnWidths: W, borders, rows });
const grayLink = (url, text) => new ExternalHyperlink({ link: url, children: [new TextRun({ text, color: GRAY, size: 18 })] });
const nb = { style: BorderStyle.NONE };
const hb = { top: nb, bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE }, left: nb, right: nb };
const headerTbl = new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [CONTENT_W - 4100, 4100],
  borders: { top: nb, bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE }, left: nb, right: nb, insideHorizontal: nb, insideVertical: nb },
  rows: [new TableRow({ children: [
    new TableCell({ width: { size: CONTENT_W - 4100, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, margins: { top: 0, bottom: 227, left: 10, right: 10 }, borders: hb,
      children: [new Paragraph({ spacing: { after: 0 }, children: [new ImageRun({ type: "png", data: fs.readFileSync("logo.png"), transformation: { width: 246, height: 60 } })] })] }),
    new TableCell({ width: { size: 4100, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, margins: { top: 0, bottom: 227, left: 10, right: 10 }, borders: hb,
      children: [
        new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 40 }, children: [new TextRun({ text: "Создание и продвижение сайтов", color: GRAY, size: 18 })] }),
        new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 40 }, children: [grayLink("https://cybermechanica.ru/", "cybermechanica.ru")] }),
        new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 0 }, children: [grayLink("tel:88314136184", "+7 831 413-61-84")] }),
      ] }),
  ] })] });
const doc = new Document({
  styles: {
    default: { document: { run: { size: 22, font: BODY_FONT }, paragraph: { spacing: { after: 200 } } } },
    paragraphStyles: [
      { id: "Title", name: "Название документа", basedOn: "Normal", next: "Normal", quickFormat: true, run: { bold: true, color: DARKGRAY, size: 40, font: BODY_FONT }, paragraph: { spacing: { after: 60 } } },
      { id: "DocDate", name: "Дата документа", basedOn: "Normal", next: "Normal", quickFormat: true, run: { color: GRAY2, size: 20 }, paragraph: { spacing: { after: 300 } } },
      { id: "Signature", name: "Подпись автора — имя", basedOn: "Normal", next: "Signature2", quickFormat: true, run: { italics: true, size: 28 }, paragraph: { alignment: AlignmentType.RIGHT, spacing: { after: 20 } } },
      { id: "Signature2", name: "Подпись автора — должность", basedOn: "Normal", next: "Normal", quickFormat: true, run: { italics: true, size: 28 }, paragraph: { alignment: AlignmentType.RIGHT, spacing: { after: 20 } } },
    ],
  },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: PAGE_H, orientation: PageOrientation.LANDSCAPE }, margin: { top: MARGIN_TB, bottom: MARGIN_TB, left: MARGIN, right: MARGIN, footer: 450 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: BODY_FONT, color: DARKGRAY, size: 22 })] })] }) },
    children: [
      headerTbl,
      new Paragraph({ text: "Комплект документов по ПД для компании", style: "Title", spacing: { before: 240, after: 60 } }),
      new Paragraph({ text: "12 ноября 2026", style: "DocDate" }),
      new Paragraph({ spacing: { after: 200 }, children: [new TextRun("Образцы документов лежат в папке «Документы_ПД_образцы» на Яндекс.Диске: "),
        new ExternalHyperlink({ link: "https://disk.yandex.ru/d/QZKXV3e4WIsqrw", children: [new TextRun({ text: "https://disk.yandex.ru/d/QZKXV3e4WIsqrw", color: LINKBLUE, underline: { type: UnderlineType.SINGLE } })] }),
        new TextRun(". Имя каждого файла начинается с номера строки таблицы.")] }),
      table,
      new Paragraph({ text: "С уважением, Барсукова-Палагина Марина.", style: "Signature", spacing: { before: 400 } }),
      new Paragraph({ text: "Старший инженер-программист подразделения web-разработок.", style: "Signature2" }),
    ] }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(process.argv[2] || "out.docx", b); console.log("ok"); });
