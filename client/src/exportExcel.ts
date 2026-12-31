// Formatted .xlsx export for «نموذج أعمال المدرسة».
//
// A real Office Open XML workbook is generated here (no spreadsheet
// library), following the audited layout spec:
//   sheets, in order: «نموذج العمل», «قاعدة البنود», «البنود الاضافيه»,
//   «تسعيرة الشركة», «طريقة الاستخدام» — the catalog sheets carry the
//   same catalog data verbatim (no second pricing is invented; the
//   «المجال العربي 567,432» pricing does not exist in the source sheet
//   and that is documented in «طريقة الاستخدام»).
//   main sheet columns: A اسم البند, B تصنيف الأعمال, C الوحدة,
//   D الكمية, E صور الأعمال, F سعر الوحدة, G الإجمالي,
//   H التفاصيل حسب المصدر, I معرف الربط الداخلي (hidden).
//   school name A3, ministry number B3:C3 (text, zeros kept),
//   zone D3:E3, district F3:H3, grand total formula in G5,
//   header row 6, data from row 7, RTL, A3 landscape print with the
//   header row repeated, live line-total formulas, prices at 2 decimals.
//   Every attached photo is embedded in column E as a TwoCellAnchor
//   (Move and Size with Cells), aspect-preserved and centered in its
//   grid slot inside the cell; the row grows to fit them.

import { CATALOG, type CatalogItem } from "../../server/src/catalog";

export interface ExcelPhoto {
  /** JPEG bytes, base64 without a data: prefix. */
  dataBase64: string;
  /** Pixel size of the thumbnail, for aspect-preserving placement. */
  width: number;
  height: number;
}

export interface ExcelRow {
  catalogId: string;
  source: "contract" | "additional";
  itemNumber: string | null;
  description: string;
  category: string;
  sourceLabel: string;
  unit: string | null;
  quantity: number | null;
  unitPrice: number | null;
  heading: boolean;
  photoCount: number;
  /** All attached photos; every one is embedded. */
  photos: ExcelPhoto[];
}

export interface ExcelFormData {
  schoolName: string;
  ministryNumber: string;
  zone: string;
  district: string;
  exportedAt: Date;
  rows: ExcelRow[];
}

const MAIN_SHEET = "نموذج العمل";
const HEADER_ROW = 6;
const FIRST_DATA_ROW = HEADER_ROW + 1;

// Palette shared with theme.css.
const NAVY = "FF16324F";
const SAGE = "FF5F826E";
const SAGE_SOFT = "FFE3EDE6";
const ALT_ROW = "FFF4F8F6";
const WHITE = "FFFFFFFF";
const BORDER_COLOR = "FFD7E0E8";
const TEXT_COLOR = "FF1A2B3C";
const DIM_COLOR = "FF5D7183";

const MONEY_FMT = "#,##0.00";
const QTY_FMT = "#,##0.00";

function esc(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function colLetter(index: number): string {
  // 0-based -> A, B, ... (only A..I are used, but keep it general).
  let n = index + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

// ---------------------------------------------------------------- styles

interface StyleSpec {
  font: number;
  fill: number;
  border: number;
  numFmt?: string;
  horizontal?: "left" | "center" | "right";
  vertical?: "center" | "top";
  wrap?: boolean;
}

const FONTS = [
  `<font><sz val="11"/><name val="Calibri"/><color rgb="${TEXT_COLOR}"/></font>`,
  `<font><b/><sz val="18"/><name val="Calibri"/><color rgb="${WHITE}"/></font>`, // title
  `<font><b/><sz val="11"/><name val="Calibri"/><color rgb="${NAVY}"/></font>`, // meta label
  `<font><sz val="11"/><name val="Calibri"/><color rgb="${TEXT_COLOR}"/></font>`, // meta value
  `<font><b/><sz val="11"/><name val="Calibri"/><color rgb="${WHITE}"/></font>`, // table header
  `<font><sz val="11"/><name val="Calibri"/><color rgb="${TEXT_COLOR}"/></font>`, // body
  `<font><b/><sz val="11"/><name val="Calibri"/><color rgb="${TEXT_COLOR}"/></font>`, // body bold
  `<font><b/><sz val="12"/><name val="Calibri"/><color rgb="${WHITE}"/></font>`, // grand total
  `<font><sz val="10"/><name val="Calibri"/><color rgb="${DIM_COLOR}"/></font>`, // note
  `<font><b/><sz val="12"/><name val="Calibri"/><color rgb="${TEXT_COLOR}"/></font>`, // school name value
];

const FILLS = [
  `<fill><patternFill patternType="none"/></fill>`,
  `<fill><patternFill patternType="gray125"/></fill>`,
  `<fill><patternFill patternType="solid"><fgColor rgb="${NAVY}"/><bgColor rgb="${NAVY}"/></patternFill></fill>`,
  `<fill><patternFill patternType="solid"><fgColor rgb="${SAGE_SOFT}"/><bgColor rgb="${SAGE_SOFT}"/></patternFill></fill>`,
  `<fill><patternFill patternType="solid"><fgColor rgb="${ALT_ROW}"/><bgColor rgb="${ALT_ROW}"/></patternFill></fill>`,
  `<fill><patternFill patternType="solid"><fgColor rgb="${SAGE}"/><bgColor rgb="${SAGE}"/></patternFill></fill>`,
  `<fill><patternFill patternType="solid"><fgColor rgb="${WHITE}"/><bgColor rgb="${WHITE}"/></patternFill></fill>`,
];

const thinSide = `<left style="thin"><color rgb="${BORDER_COLOR}"/></left><right style="thin"><color rgb="${BORDER_COLOR}"/></right><top style="thin"><color rgb="${BORDER_COLOR}"/></top><bottom style="thin"><color rgb="${BORDER_COLOR}"/></bottom>`;
const BORDERS = [
  `<border><left/><right/><top/><bottom/><diagonal/></border>`,
  `<border>${thinSide}<diagonal/></border>`,
];

const CUSTOM_NUM_FMTS: { id: number; code: string }[] = [
  { id: 164, code: MONEY_FMT },
  { id: 165, code: QTY_FMT },
];

class StyleTable {
  private specs: StyleSpec[] = [
    { font: 0, fill: 0, border: 0 }, // 0 = default
  ];
  private index = new Map<string, number>();

  id(spec: StyleSpec): number {
    const key = JSON.stringify(spec);
    const existing = this.index.get(key);
    if (existing !== undefined) return existing;
    const id = this.specs.length;
    this.specs.push(spec);
    this.index.set(key, id);
    return id;
  }

  xml(): string {
    const numFmts = CUSTOM_NUM_FMTS.map(
      (f) => `<numFmt numFmtId="${f.id}" formatCode="${esc(f.code)}"/>`,
    ).join("");
    const xfs = this.specs
      .map((spec) => {
        const numFmtId =
          spec.numFmt === MONEY_FMT
            ? 164
            : spec.numFmt === QTY_FMT
              ? 165
              : 0;
        const align =
          spec.horizontal || spec.vertical || spec.wrap
            ? `<alignment${spec.horizontal ? ` horizontal="${spec.horizontal}"` : ""}${spec.vertical ? ` vertical="${spec.vertical}"` : ""}${spec.wrap ? ` wrapText="1"` : ""}/>`
            : "";
        return `<xf numFmtId="${numFmtId}" fontId="${spec.font}" fillId="${spec.fill}" borderId="${spec.border}" xfId="0"${numFmtId ? ` applyNumberFormat="1"` : ""} applyFont="1" applyFill="1" applyBorder="1"${align ? ` applyAlignment="1"` : ""}>${align}</xf>`;
      })
      .join("");
    return (
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<numFmts count="${CUSTOM_NUM_FMTS.length}">${numFmts}</numFmts>` +
      `<fonts count="${FONTS.length}">${FONTS.join("")}</fonts>` +
      `<fills count="${FILLS.length}">${FILLS.join("")}</fills>` +
      `<borders count="${BORDERS.length}">${BORDERS.join("")}</borders>` +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      `<cellXfs count="${this.specs.length}">${xfs}</cellXfs>` +
      `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
      `</styleSheet>`
    );
  }
}

// ----------------------------------------------------------------- cells

interface Cell {
  ref: string;
  style: number;
  kind: "text" | "number" | "formula" | "blank";
  text?: string;
  value?: number;
  formula?: string;
}

function cellXml(cell: Cell): string {
  const s = cell.style ? ` s="${cell.style}"` : "";
  if (cell.kind === "text") {
    return `<c r="${cell.ref}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(cell.text ?? "")}</t></is></c>`;
  }
  if (cell.kind === "number") {
    return `<c r="${cell.ref}"${s}><v>${cell.value ?? 0}</v></c>`;
  }
  if (cell.kind === "formula") {
    // A formula whose cached result is "" (heading / unpriced row) is
    // stored as a string result; Excel recalculates on load anyway.
    if (cell.value === undefined) {
      return `<c r="${cell.ref}"${s} t="str"><f>${esc(cell.formula ?? "")}</f><v></v></c>`;
    }
    return `<c r="${cell.ref}"${s}><f>${esc(cell.formula ?? "")}</f><v>${cell.value}</v></c>`;
  }
  return `<c r="${cell.ref}"${s}/>`;
}

class SheetBuilder {
  rowsXml: string[] = [];
  merges: string[] = [];

  row(rowNum: number, height: number, cells: Cell[]) {
    this.rowsXml.push(
      `<row r="${rowNum}" ht="${height}" customHeight="1">${cells.map(cellXml).join("")}</row>`,
    );
  }
}

const textCell = (ref: string, style: number, value: string): Cell => ({
  ref,
  style,
  kind: "text",
  text: value,
});
const blankCell = (ref: string, style: number): Cell => ({
  ref,
  style,
  kind: "blank",
});
const numCell = (ref: string, style: number, value: number): Cell => ({
  ref,
  style,
  kind: "number",
  value,
});

// ------------------------------------------------------------------- zip

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc = (CRC_TABLE[(crc ^ byte) & 0xff] ?? 0) ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

interface ZipEntry {
  name: string;
  bytes: Uint8Array;
}

/** Minimal stored (uncompressed) ZIP — valid for OOXML; JPEG thumbnails
 *  are already compressed and the XML stays modest for ≤200 rows. */
function zipStore(entries: ZipEntry[], when: Date): Uint8Array {
  const encoder = new TextEncoder();
  const dosTime =
    (when.getHours() << 11) |
    (when.getMinutes() << 5) |
    Math.floor(when.getSeconds() / 2);
  const dosDate =
    ((Math.max(1980, when.getFullYear()) - 1980) << 9) |
    ((when.getMonth() + 1) << 5) |
    when.getDate();

  const chunks: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBytes = encoder.encode(entry.name);
    const crc = crc32(entry.bytes);
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true);
    local.setUint16(6, 0x0800, true); // UTF-8 names
    local.setUint16(8, 0, true); // stored
    local.setUint16(10, dosTime, true);
    local.setUint16(12, dosDate, true);
    local.setUint32(14, crc, true);
    local.setUint32(18, entry.bytes.length, true);
    local.setUint32(22, entry.bytes.length, true);
    local.setUint16(26, nameBytes.length, true);
    local.setUint16(28, 0, true);
    chunks.push(new Uint8Array(local.buffer), nameBytes, entry.bytes);

    const header = new DataView(new ArrayBuffer(46));
    header.setUint32(0, 0x02014b50, true);
    header.setUint16(4, 20, true);
    header.setUint16(6, 20, true);
    header.setUint16(8, 0x0800, true);
    header.setUint16(10, 0, true);
    header.setUint16(12, dosTime, true);
    header.setUint16(14, dosDate, true);
    header.setUint32(16, crc, true);
    header.setUint32(20, entry.bytes.length, true);
    header.setUint32(24, entry.bytes.length, true);
    header.setUint16(28, nameBytes.length, true);
    header.setUint32(42, offset, true);
    central.push(new Uint8Array(header.buffer), nameBytes);

    offset += 30 + nameBytes.length + entry.bytes.length;
  }

  const centralSize = central.reduce((sum, c) => sum + c.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, entries.length, true);
  end.setUint16(10, entries.length, true);
  end.setUint32(12, centralSize, true);
  end.setUint32(16, offset, true);

  const all = [...chunks, ...central, new Uint8Array(end.buffer)];
  const out = new Uint8Array(all.reduce((sum, c) => sum + c.length, 0));
  let pos = 0;
  for (const chunk of all) {
    out.set(chunk, pos);
    pos += chunk.length;
  }
  return out;
}

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

// ------------------------------------------------------------ sheet shell

interface ColumnSpec {
  width: number;
  hidden?: boolean;
}

interface SheetSpec {
  name: string;
  columns: ColumnSpec[];
  builder: SheetBuilder;
  lastRow: number;
  freezeRows?: number;
  filterRef?: string;
  printTitlesRow?: number;
  printArea?: string;
  hasDrawing?: boolean;
}

function sheetXml(spec: SheetSpec): string {
  const lastCol = colLetter(spec.columns.length - 1);
  const colsXml = spec.columns
    .map(
      (col, i) =>
        `<col min="${i + 1}" max="${i + 1}" width="${col.width}" customWidth="1"${col.hidden ? ` hidden="1"` : ""}/>`,
    )
    .join("");
  const freeze = spec.freezeRows
    ? `<pane ySplit="${spec.freezeRows}" topLeftCell="A${spec.freezeRows + 1}" activePane="bottomLeft" state="frozen"/>` +
      `<selection pane="bottomLeft" activeCell="A${spec.freezeRows + 1}" sqref="A${spec.freezeRows + 1}"/>`
    : `<selection activeCell="A1" sqref="A1"/>`;
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>` +
    `<dimension ref="A1:${lastCol}${spec.lastRow}"/>` +
    `<sheetViews><sheetView workbookViewId="0" rightToLeft="1" showGridLines="0">${freeze}</sheetView></sheetViews>` +
    `<sheetFormatPr defaultRowHeight="15"/>` +
    `<cols>${colsXml}</cols>` +
    `<sheetData>${spec.builder.rowsXml.join("")}</sheetData>` +
    (spec.filterRef ? `<autoFilter ref="${spec.filterRef}"/>` : "") +
    (spec.builder.merges.length > 0
      ? `<mergeCells count="${spec.builder.merges.length}">${spec.builder.merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>`
      : "") +
    `<pageMargins left="0.35" right="0.35" top="0.45" bottom="0.45" header="0.25" footer="0.25"/>` +
    // paperSize 8 = A3, landscape, fit to width.
    `<pageSetup paperSize="8" orientation="landscape" fitToWidth="1" fitToHeight="0"/>` +
    `<headerFooter><oddFooter><C>&amp;P / &amp;N</C></oddFooter></headerFooter>` +
    (spec.hasDrawing ? `<drawing r:id="rId1"/>` : "") +
    `</worksheet>`
  );
}

// --------------------------------------------------------------- workbook

const MAIN_COLUMNS: ColumnSpec[] = [
  { width: 62 }, // A اسم البند
  { width: 20 }, // B تصنيف الأعمال
  { width: 12 }, // C الوحدة
  { width: 13 }, // D الكمية
  { width: 38 }, // E صور الأعمال
  { width: 16 }, // F سعر الوحدة
  { width: 18 }, // G الإجمالي
  { width: 30 }, // H التفاصيل حسب المصدر
  { width: 16, hidden: true }, // I معرف الربط الداخلي
];
const MAIN_HEADERS = [
  "اسم البند",
  "تصنيف الأعمال",
  "الوحدة",
  "الكمية",
  "صور الأعمال",
  "سعر الوحدة",
  "الإجمالي",
  "التفاصيل حسب المصدر",
  "معرف الربط الداخلي",
];

/** Pixel width of column E (Calibri 11: ~7px per width unit + padding). */
const PHOTO_COL_PX = Math.round(38 * 7 + 5);
const EMU_PER_PX = 9525;

interface PhotoSlot {
  x: number;
  y: number;
  boxW: number;
  boxH: number;
}

/** Grid layout for a row's photos inside the column-E cell: every photo
 *  gets a slot, the row height grows to fit the grid (capped at Excel's
 *  409.5pt row limit by shrinking slots, never by dropping photos). */
function photoGrid(count: number): { slots: PhotoSlot[]; heightPx: number } {
  if (count === 0) return { slots: [], heightPx: 0 };
  const cols = count <= 1 ? 1 : count <= 4 ? 2 : count <= 12 ? 3 : 4;
  const pad = 4;
  const gap = 4;
  const boxW = (PHOTO_COL_PX - pad * 2 - gap * (cols - 1)) / cols;
  let boxH = boxW * 0.78;
  const gridRows = Math.ceil(count / cols);
  let heightPx = pad * 2 + gridRows * boxH + gap * (gridRows - 1);
  const maxHeightPx = 540; // 405pt, under Excel's row-height cap
  if (heightPx > maxHeightPx) {
    boxH = (maxHeightPx - pad * 2 - gap * (gridRows - 1)) / gridRows;
    heightPx = maxHeightPx;
  }
  const slots: PhotoSlot[] = [];
  for (let i = 0; i < count; i += 1) {
    const col = i % cols;
    const row = Math.floor(i / cols);
    slots.push({
      x: pad + col * (boxW + gap),
      y: pad + row * (boxH + gap),
      boxW,
      boxH,
    });
  }
  return { slots, heightPx };
}

function descriptionHeight(description: string, charsPerLine: number): number {
  const lines = description
    .split("\n")
    .reduce(
      (sum, part) => sum + Math.max(1, Math.ceil(part.length / charsPerLine)),
      0,
    );
  return Math.min(409, Math.max(30, lines * 17 + 10));
}

export function buildXlsx(data: ExcelFormData): Uint8Array {
  const styles = new StyleTable();

  const titleStyle = styles.id({
    font: 1, fill: 2, border: 0, horizontal: "center", vertical: "center",
  });
  const metaLabel = styles.id({
    font: 2, fill: 3, border: 1, horizontal: "center", vertical: "center", wrap: true,
  });
  const metaValue = styles.id({
    font: 3, fill: 6, border: 1, horizontal: "right", vertical: "center", wrap: true,
  });
  const metaValueBold = styles.id({
    font: 9, fill: 6, border: 1, horizontal: "right", vertical: "center", wrap: true,
  });
  const metaCenter = styles.id({
    font: 3, fill: 6, border: 1, horizontal: "center", vertical: "center", wrap: true,
  });
  const headerStyle = styles.id({
    font: 4, fill: 2, border: 1, horizontal: "center", vertical: "center", wrap: true,
  });
  const noteStyle = styles.id({
    font: 8, fill: 0, border: 0, horizontal: "right", vertical: "center", wrap: true,
  });
  const bodyStyle = (alt: boolean, extra: Partial<StyleSpec> = {}) =>
    styles.id({
      font: 5,
      fill: alt ? 4 : 6,
      border: 1,
      horizontal: "center",
      vertical: "center",
      wrap: true,
      ...extra,
    });
  const totalStyle = (extra: Partial<StyleSpec> = {}) =>
    styles.id({
      font: 7, fill: 5, border: 1, horizontal: "center", vertical: "center", wrap: true,
      ...extra,
    });

  // ---------------------------------------------------------- main sheet
  const main = new SheetBuilder();
  const lastDataRow = FIRST_DATA_ROW + data.rows.length - 1;
  const grandTotal = data.rows.reduce(
    (sum, row) =>
      sum +
      (row.quantity !== null && row.unitPrice !== null
        ? row.quantity * row.unitPrice
        : 0),
    0,
  );
  const totalPhotos = data.rows.reduce((sum, row) => sum + row.photoCount, 0);
  const sumFormula =
    data.rows.length > 0 ? `SUM(G${FIRST_DATA_ROW}:G${lastDataRow})` : "0";

  // Title
  main.merges.push("A1:I1");
  main.row(1, 38, [
    textCell("A1", titleStyle, "نموذج أعمال المدرسة"),
    ...["B", "C", "D", "E", "F", "G", "H", "I"].map((c) =>
      blankCell(`${c}1`, titleStyle),
    ),
  ]);

  // Labels (row 2) and values (row 3) at the audited positions:
  // school name A3, ministry B3:C3, zone D3:E3, district F3:H3.
  main.merges.push("B2:C2", "D2:E2", "F2:H2", "B3:C3", "D3:E3", "F3:H3");
  main.row(2, 24, [
    textCell("A2", metaLabel, "اسم المدرسة"),
    textCell("B2", metaLabel, "الرقم الوزاري"),
    blankCell("C2", metaLabel),
    textCell("D2", metaLabel, "الزون"),
    blankCell("E2", metaLabel),
    textCell("F2", metaLabel, "الحي"),
    blankCell("G2", metaLabel),
    blankCell("H2", metaLabel),
    blankCell("I2", metaLabel),
  ]);
  main.row(3, 28, [
    textCell("A3", metaValueBold, data.schoolName),
    // Ministry number as text so leading zeros survive.
    textCell("B3", metaCenter, data.ministryNumber),
    blankCell("C3", metaValue),
    textCell("D3", metaCenter, data.zone),
    blankCell("E3", metaValue),
    textCell("F3", metaValue, data.district),
    blankCell("G3", metaValue),
    blankCell("H3", metaValue),
    blankCell("I3", metaValue),
  ]);

  const pad2 = (n: number) => String(n).padStart(2, "0");
  const d = data.exportedAt;
  const dateText =
    `${d.getFullYear()}/${pad2(d.getMonth() + 1)}/${pad2(d.getDate())}` +
    ` ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
  main.merges.push("A4:H4");
  main.row(4, 20, [
    textCell(
      "A4",
      noteStyle,
      `تاريخ التصدير: ${dateText} · عدد البنود: ${data.rows.length} · البنود والوحدات والأسعار منقولة من الشيت المرجعي كما هي`,
    ),
  ]);

  // Grand total in G5 (live formula), label merged E5:F5.
  main.merges.push("E5:F5");
  main.row(5, 28, [
    blankCell("A5", metaValue),
    blankCell("B5", metaValue),
    blankCell("C5", metaValue),
    blankCell("D5", metaValue),
    textCell("E5", totalStyle(), "المجموع"),
    blankCell("F5", totalStyle()),
    {
      ref: "G5",
      style: totalStyle({ numFmt: MONEY_FMT }),
      kind: "formula",
      formula: sumFormula,
      value: grandTotal,
    },
    blankCell("H5", metaValue),
    blankCell("I5", metaValue),
  ]);

  // Table header (row 6)
  main.row(
    HEADER_ROW,
    34,
    MAIN_HEADERS.map((header, i) =>
      textCell(`${colLetter(i)}${HEADER_ROW}`, headerStyle, header),
    ),
  );

  // Data rows (from row 7)
  const media: {
    name: string;
    bytes: Uint8Array;
    row: number;
    slot: PhotoSlot;
    photo: ExcelPhoto;
  }[] = [];
  data.rows.forEach((row, i) => {
    const r = FIRST_DATA_ROW + i;
    const alt = i % 2 === 1;
    const center = bodyStyle(alt);
    const desc = bodyStyle(alt, { horizontal: "right" });
    const qtyStyle = bodyStyle(alt, { numFmt: QTY_FMT });
    const money = bodyStyle(alt, { numFmt: MONEY_FMT });
    const moneyBold = bodyStyle(alt, { font: 6, numFmt: MONEY_FMT });
    const lineTotal =
      row.quantity !== null && row.unitPrice !== null
        ? row.quantity * row.unitPrice
        : null;
    const details =
      `المصدر: ${row.sourceLabel}` +
      (row.itemNumber
        ? ` | رقم البند: ${row.itemNumber}`
        : " | بدون رقم في الشيت") +
      (row.heading ? " | عنوان رئيسي" : "") +
      (row.photoCount > 0 ? ` | عدد الصور: ${row.photoCount}` : "");

    main.row(
      r,
      Math.max(
        descriptionHeight(row.description, 58),
        photoGrid(row.photos.length).heightPx * 0.75,
      ),
      [
        textCell(`A${r}`, desc, row.description),
        textCell(`B${r}`, center, row.category),
        row.unit === null
          ? blankCell(`C${r}`, center)
          : textCell(`C${r}`, center, row.unit),
        row.quantity === null
          ? blankCell(`D${r}`, qtyStyle)
          : numCell(`D${r}`, qtyStyle, row.quantity),
        blankCell(`E${r}`, center),
        row.unitPrice === null
          ? blankCell(`F${r}`, money)
          : numCell(`F${r}`, money, row.unitPrice),
        {
          ref: `G${r}`,
          style: moneyBold,
          kind: "formula",
          formula: `IF(OR(D${r}="",F${r}=""),"",D${r}*F${r})`,
          value: lineTotal === null ? undefined : lineTotal,
        },
        textCell(`H${r}`, center, details),
        textCell(`I${r}`, center, row.catalogId),
      ],
    );

    const grid = photoGrid(row.photos.length);
    row.photos.forEach((photo, slotIndex) => {
      const slot = grid.slots[slotIndex];
      if (!slot) return;
      media.push({
        name: `xl/media/image${media.length + 1}.jpeg`,
        bytes: base64ToBytes(photo.dataBase64),
        row: r,
        slot,
        photo,
      });
    });
  });

  // Bottom total row + photo note.
  const totalRow = Math.max(FIRST_DATA_ROW, lastDataRow + 1);
  main.merges.push(`A${totalRow}:F${totalRow}`);
  main.row(totalRow, 28, [
    textCell(`A${totalRow}`, totalStyle(), "الإجمالي العام"),
    ...["B", "C", "D", "E", "F"].map((c) =>
      blankCell(`${c}${totalRow}`, totalStyle()),
    ),
    {
      ref: `G${totalRow}`,
      style: totalStyle({ numFmt: MONEY_FMT }),
      kind: "formula",
      formula: sumFormula,
      value: grandTotal,
    },
    textCell(
      `H${totalRow}`,
      totalStyle(),
      totalPhotos > 0 ? `عدد الصور: ${totalPhotos}` : "",
    ),
    blankCell(`I${totalRow}`, totalStyle()),
  ]);
  let mainLastRow = totalRow;
  if (totalPhotos > 0) {
    mainLastRow = totalRow + 2;
    main.merges.push(`A${mainLastRow}:H${mainLastRow}`);
    main.row(mainLastRow, 20, [
      textCell(
        `A${mainLastRow}`,
        noteStyle,
        "كل الصور المرفقة مضمّنة داخل خلية «صور الأعمال» لكل بند (Move and Size with Cells) مع الحفاظ على نسبة أبعادها.",
      ),
    ]);
  }

  // Embedded photos: TwoCellAnchor (editAs="twoCell" = Move and Size
  // with Cells), each photo aspect-fitted and centered in its slot
  // inside the column-E cell of its row.
  const drawingXml =
    media.length === 0
      ? null
      : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
        media
          .map((img, idx) => {
            const scale = Math.min(
              img.slot.boxW / Math.max(1, img.photo.width),
              img.slot.boxH / Math.max(1, img.photo.height),
            );
            const w = Math.max(1, img.photo.width * scale);
            const h = Math.max(1, img.photo.height * scale);
            const x = img.slot.x + (img.slot.boxW - w) / 2;
            const y = img.slot.y + (img.slot.boxH - h) / 2;
            const emu = (px: number) => Math.round(px * EMU_PER_PX);
            return (
              `<xdr:twoCellAnchor editAs="twoCell">` +
              `<xdr:from><xdr:col>4</xdr:col><xdr:colOff>${emu(x)}</xdr:colOff>` +
              `<xdr:row>${img.row - 1}</xdr:row><xdr:rowOff>${emu(y)}</xdr:rowOff></xdr:from>` +
              `<xdr:to><xdr:col>4</xdr:col><xdr:colOff>${emu(x + w)}</xdr:colOff>` +
              `<xdr:row>${img.row - 1}</xdr:row><xdr:rowOff>${emu(y + h)}</xdr:rowOff></xdr:to>` +
              `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${idx + 2}" name="photo-${idx + 1}"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
              `<xdr:blipFill><a:blip r:embed="rId${idx + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
              `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>` +
              `<xdr:clientData/></xdr:twoCellAnchor>`
            );
          })
          .join("") +
        `</xdr:wsDr>`;

  // ------------------------------------------------------- catalog sheets
  const contractItems = CATALOG.filter((item) => item.source === "contract");
  const additionalItems = CATALOG.filter(
    (item) => item.source === "additional",
  );
  const sumPrices = (items: CatalogItem[]) =>
    items.reduce((sum, item) => sum + (item.unitPrice ?? 0), 0);

  function catalogSheet(
    title: string,
    items: CatalogItem[],
  ): { builder: SheetBuilder; lastRow: number; dataFirst: number; dataLast: number } {
    const builder = new SheetBuilder();
    builder.merges.push("A1:G1");
    builder.row(1, 34, [
      textCell("A1", titleStyle, title),
      ...["B", "C", "D", "E", "F", "G"].map((c) =>
        blankCell(`${c}1`, titleStyle),
      ),
    ]);
    const headers = [
      "معرف الربط",
      "رقم البند",
      "تصنيف الأعمال",
      "وصف البند",
      "الوحدة",
      "الكمية الأصلية",
      "السعر الإفرادي",
    ];
    builder.row(
      2,
      30,
      headers.map((header, i) =>
        textCell(`${colLetter(i)}2`, headerStyle, header),
      ),
    );
    items.forEach((item, i) => {
      const r = 3 + i;
      const alt = i % 2 === 1;
      const center = bodyStyle(alt);
      const desc = bodyStyle(alt, { horizontal: "right" });
      const money = bodyStyle(alt, { numFmt: MONEY_FMT });
      builder.row(r, descriptionHeight(item.description, 66), [
        textCell(`A${r}`, center, item.id),
        item.number === null
          ? blankCell(`B${r}`, center)
          : textCell(`B${r}`, center, item.number),
        textCell(`C${r}`, center, item.category),
        textCell(`D${r}`, desc, item.description),
        item.unit === null
          ? blankCell(`E${r}`, center)
          : textCell(`E${r}`, center, item.unit),
        item.heading
          ? blankCell(`F${r}`, center)
          : numCell(`F${r}`, center, 1),
        item.unitPrice === null
          ? blankCell(`G${r}`, money)
          : numCell(`G${r}`, money, item.unitPrice),
      ]);
    });
    const dataFirst = 3;
    const dataLast = 2 + items.length;
    const totalR = dataLast + 1;
    builder.merges.push(`A${totalR}:F${totalR}`);
    builder.row(totalR, 26, [
      textCell(`A${totalR}`, totalStyle(), "مجموع أسعار الوحدة"),
      ...["B", "C", "D", "E", "F"].map((c) =>
        blankCell(`${c}${totalR}`, totalStyle()),
      ),
      {
        ref: `G${totalR}`,
        style: totalStyle({ numFmt: MONEY_FMT }),
        kind: "formula",
        formula: `SUM(G${dataFirst}:G${dataLast})`,
        value: sumPrices(items),
      },
    ]);
    return { builder, lastRow: totalR, dataFirst, dataLast };
  }

  const baseSheet = catalogSheet(
    "قاعدة البنود — البنود التعاقدية (بنود الإصلاحات)",
    contractItems,
  );
  const additionalSheet = catalogSheet(
    "البنود الاضافيه — الأعمال الإضافية IFM",
    additionalItems,
  );
  const catalogColumns: ColumnSpec[] = [
    { width: 14 },
    { width: 11 },
    { width: 20 },
    { width: 70 },
    { width: 12 },
    { width: 14 },
    { width: 16 },
  ];

  // ------------------------------------------------------ pricing sheet
  // Same catalog pricing as the source sheet — no second pricing exists
  // in the source, so none is invented here.
  const pricing = new SheetBuilder();
  pricing.merges.push("A1:F1", "A2:F2");
  pricing.row(1, 34, [
    textCell("A1", titleStyle, "تسعيرة الشركة"),
    ...["B", "C", "D", "E", "F"].map((c) => blankCell(`${c}1`, titleStyle)),
  ]);
  pricing.row(2, 42, [
    textCell(
      "A2",
      noteStyle,
      "الأسعار أدناه هي أسعار الشيت المرجعي نفسه كما هي (البنود التعاقدية والبنود الإضافية IFM باسم مقدم الخدمات XXXX في الشيت). لا توجد في الشيت المصدر تسعيرة ثانية، فلم تُخترع أي تسعيرة أخرى.",
    ),
  ]);
  const pricingHeaders = [
    "معرف الربط",
    "المصدر",
    "رقم البند",
    "وصف البند",
    "الوحدة",
    "السعر الإفرادي",
  ];
  pricing.row(
    3,
    30,
    pricingHeaders.map((header, i) =>
      textCell(`${colLetter(i)}3`, headerStyle, header),
    ),
  );
  CATALOG.forEach((item, i) => {
    const r = 4 + i;
    const alt = i % 2 === 1;
    const center = bodyStyle(alt);
    const desc = bodyStyle(alt, { horizontal: "right" });
    const money = bodyStyle(alt, { numFmt: MONEY_FMT });
    pricing.row(r, descriptionHeight(item.description, 66), [
      textCell(`A${r}`, center, item.id),
      textCell(
        `B${r}`,
        center,
        item.source === "contract" ? "تعاقدي" : "إضافي IFM",
      ),
      item.number === null
        ? blankCell(`C${r}`, center)
        : textCell(`C${r}`, center, item.number),
      textCell(`D${r}`, desc, item.description),
      item.unit === null
        ? blankCell(`E${r}`, center)
        : textCell(`E${r}`, center, item.unit),
      item.unitPrice === null
        ? blankCell(`F${r}`, money)
        : numCell(`F${r}`, money, item.unitPrice),
    ]);
  });
  const pricingFirst = 4;
  const pricingLast = 3 + CATALOG.length;
  const pricingTotals: [string, string, number][] = [
    [
      "مجموع أسعار البنود التعاقدية",
      `SUMIF(B${pricingFirst}:B${pricingLast},"تعاقدي",F${pricingFirst}:F${pricingLast})`,
      sumPrices(contractItems),
    ],
    [
      "مجموع أسعار البنود الإضافية IFM",
      `SUMIF(B${pricingFirst}:B${pricingLast},"إضافي IFM",F${pricingFirst}:F${pricingLast})`,
      sumPrices(additionalItems),
    ],
    [
      "المجموع الكلي لأسعار الوحدة",
      `SUM(F${pricingFirst}:F${pricingLast})`,
      sumPrices(CATALOG),
    ],
  ];
  pricingTotals.forEach(([label, formula, value], i) => {
    const r = pricingLast + 1 + i;
    pricing.merges.push(`A${r}:E${r}`);
    pricing.row(r, 26, [
      textCell(`A${r}`, totalStyle(), label),
      ...["B", "C", "D", "E"].map((c) => blankCell(`${c}${r}`, totalStyle())),
      {
        ref: `F${r}`,
        style: totalStyle({ numFmt: MONEY_FMT }),
        kind: "formula",
        formula,
        value,
      },
    ]);
  });
  const pricingLastRow = pricingLast + pricingTotals.length;

  // -------------------------------------------------------- usage sheet
  const usage = new SheetBuilder();
  usage.merges.push("A1:A1");
  usage.row(1, 34, [textCell("A1", titleStyle, "طريقة الاستخدام")]);
  const usageLines = [
    "ورقة «نموذج العمل» هي النموذج المعبّأ: اسم المدرسة في A3، الرقم الوزاري في B3:C3 (نص يحفظ الأصفار)، الزون في D3:E3، الحي في F3:H3، والمجموع في G5 بصيغة حية تجمع إجماليات البنود.",
    "رأس الجدول في الصف 6 والبنود تبدأ من الصف 7: A اسم البند، B تصنيف الأعمال، C الوحدة، D الكمية، E صور الأعمال، F سعر الوحدة، G الإجمالي (صيغة حية = الكمية × سعر الوحدة)، H التفاصيل حسب المصدر، I معرف الربط الداخلي (عمود مخفي يميّز كل بند عن مشابهه).",
    "الكمية تُكتب يدويًا وتقبل الأعشار (12.5) وفاصلة الآلاف (1,000 تعني ألفًا) والأرقام العربية؛ الكمية الصفرية أو السالبة أو الفارغة تُرفض قبل الحفظ والتصدير.",
    "كل الصور المرفقة بكل بند مضمّنة داخل خلية «صور الأعمال» بلا حد لعددها، مرتبطة بالخلية (Move and Size with Cells) مع الحفاظ على نسبة أبعادها وتوسيطها، ويزيد ارتفاع الصف عند الحاجة.",
    "ورقتا «قاعدة البنود» و«البنود الاضافيه» تحملان بنود الشيت المرجعي كاملة كما هي: 49 بندًا تعاقديًا و35 صفًا إضافيًا IFM (منها عنوانان بلا سعر)، بأرقامها وتصنيفاتها وأوصافها ووحداتها وأسعارها دون أي تعديل أو اختصار.",
    "ورقة «تسعيرة الشركة» تحمل أسعار الشيت المرجعي نفسه: مجموع أسعار البنود التعاقدية 480,535.00 ومجموع أسعار البنود الإضافية IFM ‏472,860.00.",
    "تنبيه موثّق (BLOCKED): تسعيرة «شركة مجموعة المجال العربي» بمجموع 567,432.00 غير موجودة في الشيت المصدر المسلّم، فلم تُخترع ولم تُدرج؛ أرفق ملف التسعيرة المعتمد لإضافتها.",
    "تنبيه موثّق (BLOCKED): ملف School-Photos.xlsx المرجعي لشكل المصنف لم يُرفق، فبُني التصدير على المواصفات المكتوبة وورقة «نموذج العمل» في الشيت الأصلي؛ أرفقه لمطابقة بصرية كاملة معه.",
    "الطباعة: A3 أفقي، اتجاه من اليمين لليسار، ورأس الجدول يتكرر في كل صفحة. الملف XLSX بلا ماكرو.",
  ];
  usageLines.forEach((line, i) => {
    usage.row(i + 2, Math.max(30, Math.ceil(line.length / 105) * 20 + 8), [
      textCell(`A${i + 2}`, bodyStyle(i % 2 === 1, { horizontal: "right" }), line),
    ]);
  });
  const usageLastRow = usageLines.length + 1;

  // ------------------------------------------------------------ assemble
  const sheets: SheetSpec[] = [
    {
      name: MAIN_SHEET,
      columns: MAIN_COLUMNS,
      builder: main,
      lastRow: mainLastRow,
      freezeRows: HEADER_ROW,
      filterRef:
        data.rows.length > 0
          ? `A${HEADER_ROW}:H${lastDataRow}`
          : undefined,
      printTitlesRow: HEADER_ROW,
      printArea: `$A$1:$H$${mainLastRow}`,
      hasDrawing: drawingXml !== null,
    },
    {
      name: "قاعدة البنود",
      columns: catalogColumns,
      builder: baseSheet.builder,
      lastRow: baseSheet.lastRow,
      freezeRows: 2,
      filterRef: `A2:G${baseSheet.dataLast}`,
      printTitlesRow: 2,
      printArea: `$A$1:$G$${baseSheet.lastRow}`,
    },
    {
      name: "البنود الاضافيه",
      columns: catalogColumns,
      builder: additionalSheet.builder,
      lastRow: additionalSheet.lastRow,
      freezeRows: 2,
      filterRef: `A2:G${additionalSheet.dataLast}`,
      printTitlesRow: 2,
      printArea: `$A$1:$G$${additionalSheet.lastRow}`,
    },
    {
      name: "تسعيرة الشركة",
      columns: [
        { width: 14 },
        { width: 14 },
        { width: 11 },
        { width: 70 },
        { width: 12 },
        { width: 16 },
      ],
      builder: pricing,
      lastRow: pricingLastRow,
      freezeRows: 3,
      filterRef: `A3:F${pricingLast}`,
      printTitlesRow: 3,
      printArea: `$A$1:$F$${pricingLastRow}`,
    },
    {
      name: "طريقة الاستخدام",
      columns: [{ width: 118 }],
      builder: usage,
      lastRow: usageLastRow,
      printArea: `$A$1:$A$${usageLastRow}`,
    },
  ];

  const definedNames = sheets
    .map((sheet, i) => {
      const quoted = `'${sheet.name.replace(/'/g, "''")}'`;
      const titles = sheet.printTitlesRow
        ? `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${quoted}!$${sheet.printTitlesRow}:$${sheet.printTitlesRow}</definedName>`
        : "";
      const area = sheet.printArea
        ? `<definedName name="_xlnm.Print_Area" localSheetId="${i}">${quoted}!${sheet.printArea}</definedName>`
        : "";
      return titles + area;
    })
    .join("");

  const workbookXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheets>${sheets.map((sheet, i) => `<sheet name="${esc(sheet.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets>` +
    `<definedNames>${definedNames}</definedNames>` +
    `<calcPr fullCalcOnLoad="1"/>` +
    `</workbook>`;

  const contentTypes =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    (media.length > 0
      ? `<Default Extension="jpeg" ContentType="image/jpeg"/>`
      : "") +
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    sheets
      .map(
        (_, i) =>
          `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
      )
      .join("") +
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.styles+xml"/>` +
    (drawingXml
      ? `<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
      : "") +
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
    `</Types>`;

  const rootRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
    `</Relationships>`;

  const workbookRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    sheets
      .map(
        (_, i) =>
          `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
      )
      .join("") +
    `<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `</Relationships>`;

  const iso = data.exportedAt.toISOString().replace(/\.\d+Z$/, "Z");
  const coreProps =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    `<dc:title>نموذج أعمال المدرسة${data.schoolName ? ` — ${esc(data.schoolName)}` : ""}</dc:title>` +
    `<dc:creator>نموذج أعمال المدرسة</dc:creator>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${iso}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${iso}</dcterms:modified>` +
    `</cp:coreProperties>`;

  const encoder = new TextEncoder();
  const entries: ZipEntry[] = [
    { name: "[Content_Types].xml", bytes: encoder.encode(contentTypes) },
    { name: "_rels/.rels", bytes: encoder.encode(rootRels) },
    { name: "docProps/core.xml", bytes: encoder.encode(coreProps) },
    { name: "xl/workbook.xml", bytes: encoder.encode(workbookXml) },
    { name: "xl/_rels/workbook.xml.rels", bytes: encoder.encode(workbookRels) },
    { name: "xl/styles.xml", bytes: encoder.encode(styles.xml()) },
    ...sheets.map((sheet, i) => ({
      name: `xl/worksheets/sheet${i + 1}.xml`,
      bytes: encoder.encode(sheetXml(sheet)),
    })),
  ];

  if (drawingXml) {
    const sheetRels =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>` +
      `</Relationships>`;
    const drawingRels =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      media
        .map(
          (img, idx) =>
            `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${img.name.split("/").pop()}"/>`,
        )
        .join("") +
      `</Relationships>`;
    entries.push(
      { name: "xl/worksheets/_rels/sheet1.xml.rels", bytes: encoder.encode(sheetRels) },
      { name: "xl/drawings/drawing1.xml", bytes: encoder.encode(drawingXml) },
      { name: "xl/drawings/_rels/drawing1.xml.rels", bytes: encoder.encode(drawingRels) },
      ...media.map((img) => ({ name: img.name, bytes: img.bytes })),
    );
  }

  return zipStore(entries, data.exportedAt);
}

export const XLSX_MIME =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
