const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, ExternalHyperlink,
  AlignmentType, UnderlineType, LevelFormat, HeadingLevel,
  Table, TableRow, TableCell, WidthType, BorderStyle, VerticalAlign,
  ImageRun, TableOfContents, PageBreak, ShadingType, Footer, PageNumber,
} = require("docx");

// ---------- palette ----------
const ORANGE = "EB6400";
const DARKGRAY = "504E53";
const GRAY = "808080";
const GRAY2 = "737078"; // вспомогательный серый
const RULE = "E5E5E5";
const LIGHTGRAY = "F3F3F3"; // светло-серая подложка для технических блоков
const PEACH = "FBF1E9";
const RED = "C0392B";
const LINKBLUE = "0563C1";

// Примеры терминов и определений (по алфавиту), текст определений — из статьи 3 закона 152-ФЗ.
const GLOSS_TERMS = [
  ["Обработка персональных данных", "любое действие (операция) или совокупность действий (операций), совершаемых с использованием средств автоматизации или без использования таких средств с персональными данными, включая сбор, запись, систематизацию, накопление, хранение, уточнение (обновление, изменение), извлечение, использование, передачу (распространение, предоставление, доступ), обезличивание, блокирование, удаление, уничтожение персональных данных."],
  ["Оператор", "государственный орган, муниципальный орган, юридическое или физическое лицо, самостоятельно или совместно с другими лицами организующие и (или) осуществляющие обработку персональных данных, а также определяющие цели обработки персональных данных, состав персональных данных, подлежащих обработке, действия (операции), совершаемые с персональными данными."],
  ["Персональные данные", "любая информация, относящаяся к прямо или косвенно определённому или определяемому физическому лицу (субъекту персональных данных)."],
  ];
const MONO = "Courier New";
const ORANGEDARK = "833C0B"; // тёмно-оранжевый оттенок палитры Word: разрыв (комментарий) в примере
const BODY_FONT = "Calibri";

// ширина текстового поля в твипах (страница 12240, поля 1100/1100 => 10040)
const PAGE_W = 12240, PAGE_H = 15840, MARGIN = 1100, MARGIN_TB = 1000;
const CONTENT_W = PAGE_W - MARGIN * 2; // 10040

// Закэшированные записи оглавления с реальными номерами страниц — заполняются на втором проходе сборки.
let CACHED_TOC = null;
try {
  CACHED_TOC = JSON.parse(fs.readFileSync("toc_cache.json", "utf-8"));
} catch (e) {
  CACHED_TOC = null;
}

function link(url, text) {
  return new ExternalHyperlink({
    link: url,
    children: [new TextRun({ text: text || url, color: LINKBLUE, underline: { type: UnderlineType.SINGLE } })],
  });
}
function grayLink(url, text) {
  return new ExternalHyperlink({ link: url, children: [new TextRun({ text, color: GRAY, size: 18 })] });
}
function bold(text, extra = {}) { return new TextRun({ text, bold: true, ...extra }); }
function italic(text, extra = {}) { return new TextRun({ text, italics: true, ...extra }); }
function plain(text, extra = {}) { return new TextRun({ text, ...extra }); }
function mono(text, extra = {}) { return new TextRun({ text, font: MONO, size: 20, ...extra }); }
function labelRun(text) { return new TextRun({ text, bold: true, style: "LabelRun" }); }

function p(runsOrText, opts = {}) {
  const children = Array.isArray(runsOrText) ? runsOrText : [new TextRun(runsOrText)];
  return new Paragraph({ children, ...opts });
}

function h1(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_1 });
}
function h2(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_2 });
}
function h3(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_3 });
}
function h4(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_4 });
}
function h5(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_5 });
}
function h6(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_6 });
}

function bulletItem(runs) {
  return new Paragraph({ children: runs, style: "ListBulletStyle", numbering: { reference: "tmpl-bullets", level: 0 } });
}
function bibItem(runs) {
  return new Paragraph({ children: runs, style: "BibStyle", numbering: { reference: "tmpl-bib", level: 0 } });
}
function numberedItem(runs, instance = 0) {
  return new Paragraph({ children: runs, style: "ListNumberStyle", numbering: { reference: "tmpl-numbered", level: 0, instance } });
}
function skeletonItem(runs, level = 0) {
  return new Paragraph({
    children: runs,
    style: "SkeletonStyle",
    numbering: { reference: "tmpl-skeleton", level },
  });
}

// Одноячеечная таблица с рыжей полосой слева и настоящими внутренними
// полями со всех сторон. Используется для всех вариантов цитат и врезок:
// полоса всегда стоит ровно по полю текста (рамка абзаца сдвигается влево
// или вправо в зависимости от indent/space и не выравнивается надёжно),
// заливка (если есть) — один сплошной прямоугольник, текст нигде не
// упирается в край.
// Небольшой зазор после рамки: без него следующий абзац прилипает к таблице-рамке.
function boxGap() {
  return new Paragraph({
    spacing: { before: 0, after: 0, line: 200, lineRule: "exact" },
    children: [new TextRun({ text: "", size: 8 })],
  });
}
function accentBox(paragraphs, fill, margins, barSize = 18, barColor = ORANGE) {
  const cellBorders = {
    top: { style: BorderStyle.NONE },
    bottom: { style: BorderStyle.NONE },
    right: { style: BorderStyle.NONE },
    left: { style: BorderStyle.SINGLE, size: barSize, color: barColor },
  };
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    borders: cellBorders,
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          new TableCell({
            width: { size: CONTENT_W, type: WidthType.DXA },
            shading: fill ? { type: ShadingType.CLEAR, fill } : undefined,
            margins: margins || { top: 160, bottom: 160, left: 260, right: 220 },
            borders: cellBorders,
            children: paragraphs,
          }),
        ],
      }),
    ],
  });
}
// Одноячеечная таблица без цветной полосы — тонкая серая рамка со всех
// сторон и светло-серая заливка. Используется для блоков, которым нужно
// просто визуально отделиться от окружающего текста, без ассоциации с
// цитатой или врезкой (пример текста документа).
function plainBox(paragraphs, fill, margins) {
  const cellBorders = {
    top: { style: BorderStyle.SINGLE, size: 2, color: RULE },
    bottom: { style: BorderStyle.SINGLE, size: 2, color: RULE },
    left: { style: BorderStyle.SINGLE, size: 2, color: RULE },
    right: { style: BorderStyle.SINGLE, size: 2, color: RULE },
  };
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    borders: cellBorders,
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          new TableCell({
            width: { size: CONTENT_W, type: WidthType.DXA },
            shading: fill ? { type: ShadingType.CLEAR, fill } : undefined,
            margins: margins || { top: 160, bottom: 160, left: 220, right: 220 },
            borders: cellBorders,
            children: paragraphs,
          }),
        ],
      }),
    ],
  });
}
function quoteSimple(text, extra = []) {
  return [accentBox(
    [
      new Paragraph({
        children: [new TextRun({ text: `«${text}»` }), ...extra],
        style: "QuoteSimple",
        spacing: { after: 0 },
      }),
    ],
    undefined,
    { top: 120, bottom: 120, left: 260, right: 220 }
  ), boxGap()];
}
function quoteBlock(paragraphsText, source) {
  const lastIdx = paragraphsText.length - 1;
  const children = paragraphsText.map((t, i) =>
    new Paragraph({
      children: [new TextRun({ text: t })],
      style: "QuoteBlock",
      spacing: { after: i === lastIdx && !source ? 0 : 80 },
    })
  );
  if (source) {
    children.push(new Paragraph({
      children: [new TextRun({ text: `— ${source}` })],
      style: "QuoteBlockSource",
      spacing: { after: 0 },
    }));
  }
  return [accentBox(children, PEACH), boxGap()];
}
// Примечание начинается либо со звёздочки в верхнем индексе, либо со слова «Примечание:» жирным.
function note(text, kind = "star") {
  const lead = kind === "star"
    ? new TextRun({ text: "*", superScript: true })
    : new TextRun({ text: "Примечание: ", bold: true });
  return new Paragraph({ children: [lead, new TextRun({ text })], style: "NoteStyle" });
}
function callout(leadText, restText) {
  return [accentBox(
    [
      new Paragraph({
        children: [new TextRun({ text: leadText, bold: true }), new TextRun({ text: restText })],
        style: "CalloutStyle",
        spacing: { after: 0 },
      }),
    ],
    PEACH
  ), boxGap()];
}
function exampleMono(text, opts = {}) {
  return new Paragraph({ children: [new TextRun({ text, font: MONO, size: 20 })], style: "DocExample", ...opts });
}
function exampleGap(text) {
  return new Paragraph({ children: [new TextRun({ text, italics: true, color: ORANGEDARK })], style: "DocExampleGap" });
}
function whereToSee(label, rest) {
  return new Paragraph({
    children: [
      new TextRun({ text: label, bold: true, color: GRAY2 }),
      new TextRun({ text: rest, size: 20 }),
    ],
    // Отступ сверху нужен, чтобы строка не прилипала к рамке примера над ней.
    spacing: { before: 160, after: 200 },
  });
}

function headerBlock() {
  return [
        // ---------- header: logo + contacts ----------
        new Table({
          width: { size: CONTENT_W, type: WidthType.DXA },
          columnWidths: [5940, 4100],
          margins: { top: 0, bottom: 0, left: 10, right: 10 },
          borders: {
            top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" },
            left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE },
            insideHorizontal: { style: BorderStyle.NONE }, insideVertical: { style: BorderStyle.NONE },
          },
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 5940, type: WidthType.DXA },
                  verticalAlign: VerticalAlign.CENTER,
                  // Нижняя граница ячейки 0,5 пт, #CCCCCC; отступ текста от неё 0,4 см (227 твип).
                  margins: { top: 0, bottom: 227, left: 10, right: 10 },
                  borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } },
                  children: [
                    new Paragraph({
                      spacing: { after: 0 },
                      children: [new ImageRun({ type: "png", data: fs.readFileSync("logo.png"), transformation: { width: 246, height: 60 } })],
                    }),
                  ],
                }),
                new TableCell({
                  width: { size: 4100, type: WidthType.DXA },
                  verticalAlign: VerticalAlign.CENTER,
                  margins: { top: 0, bottom: 227, left: 10, right: 10 },
                  borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } },
                  children: [
                    new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 40 }, children: [new TextRun({ text: "Создание и продвижение сайтов", color: GRAY, size: 18 })] }),
                    new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 40 }, children: [grayLink("https://cybermechanica.ru/", "cybermechanica.ru")] }),
                    new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 0 }, children: [grayLink("tel:88314136184", "+7 831 413-61-84")] }),
                  ],
                }),
              ],
            }),
          ],
        }),
  ];
}

// ---------- текст письма берётся из сохранённого файла без изменений ----------
const LINES = fs.readFileSync("uvedomlenie.md", "utf-8").replace(/\r/g, "").split("\n");
function runsFromMd(s, base = {}) {
  const out = [];
  const re = /(\*\*[^*]+\*\*|`[^`]+`|https?:\/\/\S+)/g;
  let last = 0, m;
  while ((m = re.exec(s))) {
    if (m.index > last) out.push(new TextRun({ text: s.slice(last, m.index), ...base }));
    const t = m[0];
    if (t.startsWith("**")) out.push(new TextRun({ text: t.slice(2, -2), bold: true, ...base }));
    else if (t.startsWith("`")) out.push(new TextRun({ text: t.slice(1, -1), style: "InterfaceLabel", font: MONO, size: 22 }));
    else out.push(new ExternalHyperlink({ link: t, children: [new TextRun({ text: t, color: LINKBLUE, underline: { type: UnderlineType.SINGLE }, ...base })] }));
    last = m.index + t.length;
  }
  if (last < s.length) out.push(new TextRun({ text: s.slice(last), ...base }));
  return out;
}
const children = [...headerBlock()];
let i = 0, mode = "head";
// Блок реквизитов: строки до названия уведомления.
const reqLines = [];
while (i < LINES.length && !LINES[i].startsWith("**Уведомление")) {
  const l = LINES[i].replace(/\s+$/, "");
  if (l) reqLines.push(l);
  i++;
}
reqLines.forEach((l, k) => children.push(new Paragraph({ children: runsFromMd(l), spacing: { before: k === 0 ? 240 : 0, after: k === reqLines.length - 1 ? 120 : 40 } })));
// Название уведомления — стиль «Название документа».
children.push(new Paragraph({ text: LINES[i].replace(/\*\*/g, "").trim(), style: "Title", spacing: { before: 240, after: 240 } }));
i++;
let inSources = false, inSign = false;
for (; i < LINES.length; i++) {
  const raw = LINES[i];
  const l = raw.replace(/\s+$/, "");
  if (!l) { inSign = false; continue; }
  if (l === "С уважением,") {
    children.push(new Paragraph({ text: l, style: "Signature", spacing: { before: 240, after: 20 } }));
    inSign = true; continue;
  }
  if (inSign) { children.push(new Paragraph({ text: l, style: "Signature2" })); continue; }
  if (l === "**Источники**") { children.push(new Paragraph({ text: "Источники", heading: HeadingLevel.HEADING_4, spacing: { before: 360, after: 120 } })); inSources = true; continue; }
  if (inSources && /^\d+\.\s/.test(l)) { children.push(bibItem(runsFromMd(l.replace(/^\d+\.\s/, "")))); continue; }
  if (l.startsWith("- ")) { children.push(bulletItem(runsFromMd(l.slice(2)))); continue; }
  children.push(new Paragraph({ children: runsFromMd(l), keepNext: /:\*{0,2}$/.test(l) }));
}

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "tmpl-bullets",
        levels: [
          { level: 0, format: LevelFormat.BULLET, text: "●", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
        ],
      },
      {
        // Список литературы: 9 пт, отступ номера 0,63 см.
        reference: "tmpl-bib",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { run: { size: 18 }, paragraph: { indent: { left: 720, hanging: 360 } } } }],
      },
      {
        reference: "tmpl-numbered",
        levels: [
          { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
        ],
      },
      {
        // Отступ и висячая строка (hanging) подобраны отдельно под ширину
        // номера на каждом уровне («1.» короче «1.1.»), иначе зазор перед
        // текстом получается то огромным, то почти нулевым.
        reference: "tmpl-skeleton",
        levels: [
          { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
            style: { run: { bold: true, size: 20 }, paragraph: { indent: { left: 400, hanging: 400 } } } },
          { level: 1, format: LevelFormat.DECIMAL, text: "%1.%2.", alignment: AlignmentType.LEFT,
            style: { run: { bold: true, size: 20 }, paragraph: { indent: { left: 1000, hanging: 600 } } } },
        ],
      },
    ],
  },
  styles: {
    default: {
      document: {
        run: { size: 24, font: BODY_FONT },
        paragraph: { spacing: { after: 200 } },
      },
    },
    paragraphStyles: [
      {
        id: "Title", name: "Название документа", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { bold: true, color: DARKGRAY, size: 40, font: BODY_FONT },
        paragraph: { spacing: { after: 60 } },
      },
      {
        id: "DocDate", name: "Дата документа", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { color: GRAY2, size: 20 },
        paragraph: { spacing: { after: 300 } },
      },
      {
        id: "Heading1", name: "Заголовок 1 (раздел)", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { bold: true, color: DARKGRAY, size: 36 },
        paragraph: {
          spacing: { before: 360, after: 220 },
          border: { bottom: { style: BorderStyle.SINGLE, size: 6, space: 4, color: ORANGE } },
          keepNext: true, outlineLevel: 0,
        },
      },
      // Заголовок между линиями: отбивка сверху, подпись и такая же линия под ней. Два варианта линии.
      { id: "HrOrange", name: "Отбивка: оранжевая линия", basedOn: "Normal", next: "HrSpacer", quickFormat: true,
        paragraph: { keepNext: true, spacing: { before: 160, after: 0 }, border: { bottom: { style: BorderStyle.SINGLE, size: 4, space: 1, color: ORANGE } } } },
      { id: "HrDashed", name: "Отбивка: серый пунктир", basedOn: "Normal", next: "HrSpacer", quickFormat: true,
        paragraph: { keepNext: true, spacing: { before: 160, after: 0 }, border: { bottom: { style: BorderStyle.DASHED, size: 6, space: 1, color: "CCCCCC" } } } },
      // Пустой абзац без рамки между двумя одинаковыми линиями: иначе Word склеивает их в одну.
      { id: "HrSpacer", name: "Отбивка: разделитель", basedOn: "Normal", next: "FramedHeadingOrange", quickFormat: true,
        run: { size: 4 }, paragraph: { keepNext: true, spacing: { before: 0, after: 0, line: 160, lineRule: "exact" } } },
      { id: "FramedHeadingOrange", name: "Заголовок между линиями (оранжевый)", basedOn: "Heading1", next: "Normal", quickFormat: true,
        paragraph: { keepNext: true, spacing: { before: 0 }, outlineLevel: 9, border: { bottom: { style: BorderStyle.SINGLE, size: 4, space: 9, color: ORANGE } } } },
      { id: "FramedHeadingDashed", name: "Заголовок между линиями (пунктир)", basedOn: "Heading1", next: "Normal", quickFormat: true,
        paragraph: { keepNext: true, spacing: { before: 0 }, outlineLevel: 9, border: { bottom: { style: BorderStyle.DASHED, size: 6, space: 9, color: "CCCCCC" } } } },
      {
        // Тот же визуальный вес, что у Заголовка 1, для подписи «Содержание» — но не попадает
        // в само оглавление: outlineLevel 9 = обычный текст, вне структуры поля TOC.
        id: "ContentsHeading", name: "Заголовок содержания", basedOn: "Heading1", next: "Normal", quickFormat: true,
        // Линия под подписью ниже, чем у обычного заголовка: подпись стоит ровно посередине между линиями.
        paragraph: { outlineLevel: 9, border: { bottom: { style: BorderStyle.SINGLE, size: 6, space: 9, color: ORANGE } } },
      },
      {
        id: "Heading2", name: "Заголовок 2 (подраздел)", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { bold: true, color: "000000", size: 30 },
        paragraph: {
          spacing: { before: 280, after: 160 },
          keepNext: true, outlineLevel: 1,
        },
      },
      {
        id: "Heading3", name: "Заголовок 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { bold: true, color: DARKGRAY, size: 26 },
        paragraph: { spacing: { before: 220, after: 140 }, keepNext: true, outlineLevel: 2 },
      },
      {
        id: "Heading4", name: "Заголовок 4 (подзаголовок)", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { bold: true, color: DARKGRAY, size: 22 },
        paragraph: { spacing: { before: 160, after: 120 }, keepNext: true, outlineLevel: 3 },
      },
      {
        id: "Heading5", name: "Заголовок 5", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { bold: true, italics: true, color: DARKGRAY, size: 22 },
        paragraph: { spacing: { before: 140, after: 100 }, keepNext: true, outlineLevel: 4 },
      },
      {
        id: "Heading6", name: "Заголовок 6", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { italics: true, color: GRAY2, size: 22 },
        paragraph: { spacing: { before: 120, after: 90 }, keepNext: true, outlineLevel: 5 },
      },
      {
        id: "ListBulletStyle", name: "Список маркированный", basedOn: "ListParagraph", next: "ListBulletStyle", quickFormat: true,
        paragraph: { spacing: { after: 120 } },
      },
      {
        id: "BibStyle", name: "Список литературы", basedOn: "ListParagraph", next: "BibStyle", quickFormat: true,
        run: { size: 18 },
        paragraph: { spacing: { after: 120, line: 240 } },
      },
      {
        id: "ListNumberStyle", name: "Список нумерованный", basedOn: "ListParagraph", next: "ListNumberStyle", quickFormat: true,
        paragraph: { spacing: { after: 120 } },
      },
      {
        id: "SkeletonStyle", name: "Скелет документа", basedOn: "ListParagraph", next: "SkeletonStyle", quickFormat: true,
        run: { size: 20 },
        paragraph: { spacing: { after: 120 } },
      },
      {
        id: "QuoteSimple", name: "Цитата", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { italics: true, size: 26 },
        paragraph: {
          spacing: { after: 200 },
        },
      },
      {
        id: "QuoteBlock", name: "Цитата развёрнутая", basedOn: "Normal", next: "QuoteBlock", quickFormat: true,
        run: { italics: true },
        paragraph: {},
      },
      {
        id: "QuoteBlockSource", name: "Источник цитаты", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { italics: false, color: GRAY2, size: 18 },
        paragraph: {},
      },
      {
        id: "NoteStyle", name: "Примечание", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { italics: true, color: RED, size: 18 },
        paragraph: { spacing: { after: 200 } },
      },
      {
        id: "CalloutStyle", name: "Врезка для специалиста", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 18 },
        paragraph: {},
      },
      {
        id: "DocExample", name: "Пример текста документа", basedOn: "Normal", next: "DocExample", quickFormat: true,
        run: { font: MONO, size: 20 },
        paragraph: { spacing: { after: 60 } },
      },
      {
        id: "DocExampleGap", name: "Разрыв примера", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { italics: true, color: ORANGEDARK },
        paragraph: { spacing: { after: 120 } },
      },
      {
        id: "Caption", name: "Подпись к рисунку", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { italics: true, color: GRAY2, size: 18 },
        paragraph: { alignment: AlignmentType.CENTER, spacing: { after: 240 } },
      },
      {
        id: "StepMark", name: "Шаг: номер или маркер", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { bold: true, color: ORANGE, size: 40 },
        paragraph: { alignment: AlignmentType.CENTER, spacing: { after: 0 } },
      },
      {
        id: "StepTitle", name: "Шаг: название", basedOn: "Normal", next: "StepText", quickFormat: true,
        run: { bold: true },
        paragraph: { spacing: { after: 40 }, keepNext: true },
      },
      {
        id: "StepText", name: "Шаг: описание", basedOn: "Normal", next: "Normal", quickFormat: true,
        paragraph: { spacing: { after: 0 } },
      },
      {
        id: "CellHeading", name: "Заголовок в ячейке", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { bold: true, allCaps: true },
        paragraph: { spacing: { after: 80 }, keepNext: true },
      },
      {
        id: "Signature", name: "Подпись автора — имя", basedOn: "Normal", next: "Signature2", quickFormat: true,
        run: { italics: true, size: 28 },
        paragraph: { alignment: AlignmentType.RIGHT, spacing: { after: 20 } },
      },
      {
        id: "Signature2", name: "Подпись автора — должность", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { italics: true, size: 28 },
        paragraph: { alignment: AlignmentType.RIGHT, spacing: { after: 20 } },
      },
      // Стили записей оглавления — переопределены, чтобы уйти от стандартного синего цвета ссылок
      {
        id: "TOC1", name: "Оглавление 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { bold: true, color: DARKGRAY, size: 22 },
        paragraph: { spacing: { after: 120 }, tabStops: [{ type: "right", position: CONTENT_W, leader: "dot" }] },
      },
      {
        id: "TOC2", name: "Оглавление 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { color: DARKGRAY, size: 22 },
        paragraph: { indent: { left: 360 }, spacing: { after: 100 }, tabStops: [{ type: "right", position: CONTENT_W, leader: "dot" }] },
      },
    ],
    characterStyles: [
      {
        // Термин с определением, вариант 1: чёрный жирный, подчёркнут чёрным пунктиром. Им же набирается глоссарий.
        id: "TermRun", name: "Термин (чёрный пунктир)", basedOn: "DefaultParagraphFont", quickFormat: true,
        run: { bold: true, color: "000000", underline: { type: UnderlineType.DOTTED, color: "000000" } },
      },
      {
        // Термин с определением, вариант 2: рыжий жирный курсив.
        id: "TermRunOrange", name: "Термин (рыжий курсив)", basedOn: "DefaultParagraphFont", quickFormat: true,
        run: { bold: true, italics: true, color: ORANGE },
      },
      {
        id: "LabelRun", name: "Метка", basedOn: "DefaultParagraphFont", quickFormat: true,
        run: { bold: true, size: 24 },
      },
      {
        id: "InterfaceLabel", name: "Надпись интерфейса", basedOn: "DefaultParagraphFont", quickFormat: true,
        run: { font: MONO, size: 20 },
      },
      {
        id: "DocTitleInline", name: "Название документа в тексте", basedOn: "DefaultParagraphFont", quickFormat: true,
        run: { italics: true },
      },
    ],
  },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: PAGE_H }, margin: { top: MARGIN_TB, bottom: MARGIN_TB, left: MARGIN, right: MARGIN, footer: 450 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: BODY_FONT, color: DARKGRAY, size: 22 })] })] }) },
    children,
  }],
});
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync("letter.docx", buf); console.log("done"); });
