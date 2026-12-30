// Formatted .xlsx export for «نموذج أعمال المدرسة».
//
// A real Office Open XML workbook is generated here (no spreadsheet
// library): RTL sheet, navy/sage styling matching the app, wrapped item
// text, true numeric cells, live Excel formulas for every line total and
// the grand total, embedded photo thumbnails, frozen header row, filter,
// and A4-landscape print setup with a repeating header row.

export interface ExcelPhoto {
  /** JPEG bytes, base64 without a data: prefix. */
  dataBase64: string;
}

export interface ExcelRow {
  itemNumber: string | null;
  description: string;
  category: string;
  sourceLabel: string;
  unit: string | null;
  quantity: number | null;
  unitPrice: number | null;
  photoCount: number;
  /** Up to 3 thumbnails are embedded; photoCount keeps the true total. */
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

const MAX_THUMBNAILS_PER_ROW = 3;
const SHEET_NAME = "نموذج أعمال المدرسة";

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
  // 0-based -> A, B, ... (only A..K are used, but keep it general).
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
  `<font><i/><sz val="10"/><name val="Calibri"/><color rgb="${DIM_COLOR}"/></font>`, // note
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
    return `<c r="${cell.ref}"${s}><f>${esc(cell.formula ?? "")}</f><v>${cell.value ?? 0}</v></c>`;
  }
  return `<c r="${cell.ref}"${s}/>`;
}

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
 *  are already compressed and the XML stays modest for ≤50 rows. */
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

// --------------------------------------------------------------- workbook

const COLUMNS = [
  { header: "م", width: 6 },
  { header: "رقم البند", width: 11 },
  { header: "البند", width: 64 },
  { header: "تصنيف الأعمال", width: 20 },
  { header: "المصدر", width: 13 },
  { header: "الوحدة", width: 12 },
  { header: "الكمية", width: 13 },
  { header: "سعر الوحدة", width: 16 },
  { header: "الإجمالي", width: 18 },
  { header: "عدد الصور", width: 11 },
  { header: "الصور", width: 30 },
];

const HEADER_ROW = 6;
const FIRST_DATA_ROW = HEADER_ROW + 1;

function descriptionHeight(description: string, hasPhotos: boolean): number {
  const lines = description
    .split("\n")
    .reduce((sum, part) => sum + Math.max(1, Math.ceil(part.length / 58)), 0);
  const textHeight = Math.min(180, Math.max(30, lines * 17 + 10));
  return hasPhotos ? Math.max(textHeight, 68) : textHeight;
}

export function buildXlsx(data: ExcelFormData): Uint8Array {
  const styles = new StyleTable();
  const hasPhotos = data.rows.some((row) => row.photos.length > 0);
  const colCount = hasPhotos ? COLUMNS.length : COLUMNS.length - 1;
  const lastCol = colLetter(colCount - 1);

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
  const metaNumber = styles.id({
    font: 3, fill: 6, border: 1, horizontal: "center", vertical: "center",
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

  const rowsXml: string[] = [];
  const merges: string[] = [];

  const putRow = (
    rowNum: number,
    height: number,
    cells: Cell[],
  ) => {
    rowsXml.push(
      `<row r="${rowNum}" ht="${height}" customHeight="1">${cells.map(cellXml).join("")}</row>`,
    );
  };
  const text = (ref: string, style: number, value: string): Cell => ({
    ref, style, kind: "text", text: value,
  });
  const blank = (ref: string, style: number): Cell => ({
    ref, style, kind: "blank",
  });

  // Title
  merges.push(`A1:${lastCol}1`);
  putRow(1, 38, [
    text("A1", titleStyle, SHEET_NAME),
    ...Array.from({ length: colCount - 1 }, (_, i) =>
      blank(`${colLetter(i + 1)}1`, titleStyle),
    ),
  ]);

  // School meta block: label (A:B) + value (C:F), label (G:H) + value (I:last)
  const pad = (n: number) => String(n).padStart(2, "0");
  const d = data.exportedAt;
  const dateText =
    `${d.getFullYear()}/${pad(d.getMonth() + 1)}/${pad(d.getDate())}` +
    ` ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  const metaRows: [string, string, string, string | number][] = [
    ["اسم المدرسة", data.schoolName || "—", "الرقم الوزاري", data.ministryNumber || "—"],
    ["الزون", data.zone || "—", "الحي", data.district || "—"],
    ["تاريخ التصدير", dateText, "عدد البنود", data.rows.length],
  ];
  metaRows.forEach(([label1, value1, label2, value2], i) => {
    const r = 2 + i;
    merges.push(`A${r}:B${r}`, `C${r}:F${r}`, `G${r}:H${r}`, `I${r}:${lastCol}${r}`);
    const value1Style = i === 0 ? metaValueBold : metaValue;
    putRow(r, 24, [
      text(`A${r}`, metaLabel, label1),
      blank(`B${r}`, metaLabel),
      text(`C${r}`, value1Style, String(value1)),
      blank(`D${r}`, metaValue),
      blank(`E${r}`, metaValue),
      blank(`F${r}`, metaValue),
      text(`G${r}`, metaLabel, label2),
      blank(`H${r}`, metaLabel),
      typeof value2 === "number"
        ? { ref: `I${r}`, style: metaNumber, kind: "number", value: value2 }
        : text(`I${r}`, metaValue, value2),
      ...Array.from({ length: colCount - 9 }, (_, k) =>
        blank(`${colLetter(9 + k)}${r}`, metaValue),
      ),
    ]);
  });

  // Spacer
  putRow(5, 8, []);

  // Table header
  putRow(
    HEADER_ROW,
    34,
    COLUMNS.slice(0, colCount).map((col, i) =>
      text(`${colLetter(i)}${HEADER_ROW}`, headerStyle, col.header),
    ),
  );

  // Data rows
  let grandTotal = 0;
  let totalPhotos = 0;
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
    if (lineTotal !== null) grandTotal += lineTotal;
    totalPhotos += row.photoCount;

    const cells: Cell[] = [
      { ref: `A${r}`, style: center, kind: "number", value: i + 1 },
      text(`B${r}`, center, row.itemNumber ?? "—"),
      text(`C${r}`, desc, row.description),
      text(`D${r}`, center, row.category),
      text(`E${r}`, center, row.sourceLabel),
      text(`F${r}`, center, row.unit ?? "—"),
      row.quantity === null
        ? blank(`G${r}`, qtyStyle)
        : { ref: `G${r}`, style: qtyStyle, kind: "number", value: row.quantity },
      row.unitPrice === null
        ? blank(`H${r}`, money)
        : { ref: `H${r}`, style: money, kind: "number", value: row.unitPrice },
      lineTotal === null
        ? blank(`I${r}`, moneyBold)
        : {
            ref: `I${r}`,
            style: moneyBold,
            kind: "formula",
            formula: `IF(OR(G${r}="",H${r}=""),"",G${r}*H${r})`,
            value: lineTotal,
          },
      { ref: `J${r}`, style: center, kind: "number", value: row.photoCount },
    ];
    if (hasPhotos) cells.push(blank(`K${r}`, center));
    putRow(r, descriptionHeight(row.description, row.photos.length > 0), cells);
  });

  const lastDataRow = FIRST_DATA_ROW + data.rows.length - 1;
  const totalRow = lastDataRow + 1;
  merges.push(`A${totalRow}:H${totalRow}`);
  putRow(totalRow, 28, [
    text(`A${totalRow}`, totalStyle(), "الإجمالي العام"),
    ...["B", "C", "D", "E", "F", "G", "H"].map((c) =>
      blank(`${c}${totalRow}`, totalStyle()),
    ),
    {
      ref: `I${totalRow}`,
      style: totalStyle({ numFmt: MONEY_FMT }),
      kind: "formula",
      formula:
        data.rows.length > 0
          ? `SUM(I${FIRST_DATA_ROW}:I${lastDataRow})`
          : "0",
      value: grandTotal,
    },
    {
      ref: `J${totalRow}`,
      style: totalStyle(),
      kind: "formula",
      formula:
        data.rows.length > 0
          ? `SUM(J${FIRST_DATA_ROW}:J${lastDataRow})`
          : "0",
      value: totalPhotos,
    },
    ...(hasPhotos ? [blank(`K${totalRow}`, totalStyle())] : []),
  ]);

  let lastRow = totalRow;
  if (hasPhotos) {
    lastRow = totalRow + 2;
    merges.push(`A${lastRow}:${lastCol}${lastRow}`);
    putRow(lastRow, 20, [
      text(
        `A${lastRow}`,
        noteStyle,
        `الصور المرفقة مضمّنة مصغّرة في عمود الصور (حتى ${MAX_THUMBNAILS_PER_ROW} صور لكل بند)، والعدد الكلي لكل بند في عمود «عدد الصور».`,
      ),
    ]);
  }

  // Embedded thumbnails (drawing part)
  const media: { name: string; bytes: Uint8Array; row: number; slot: number }[] = [];
  data.rows.forEach((row, i) => {
    row.photos.slice(0, MAX_THUMBNAILS_PER_ROW).forEach((photo, slot) => {
      media.push({
        name: `xl/media/image${media.length + 1}.jpeg`,
        bytes: base64ToBytes(photo.dataBase64),
        row: FIRST_DATA_ROW + i,
        slot,
      });
    });
  });

  const EMU_PER_PX = 9525;
  const thumbPx = 60;
  const drawingXml =
    media.length === 0
      ? null
      : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
        media
          .map((img, idx) => {
            const colOffset = (4 + img.slot * (thumbPx + 4)) * EMU_PER_PX;
            return (
              `<xdr:oneCellAnchor><xdr:from><xdr:col>10</xdr:col><xdr:colOff>${colOffset}</xdr:colOff>` +
              `<xdr:row>${img.row - 1}</xdr:row><xdr:rowOff>${4 * EMU_PER_PX}</xdr:rowOff></xdr:from>` +
              `<xdr:ext cx="${thumbPx * EMU_PER_PX}" cy="${thumbPx * EMU_PER_PX}"/>` +
              `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${idx + 2}" name="photo-${idx + 1}"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
              `<xdr:blipFill><a:blip r:embed="rId${idx + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
              `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${thumbPx * EMU_PER_PX}" cy="${thumbPx * EMU_PER_PX}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>` +
              `<xdr:clientData/></xdr:oneCellAnchor>`
            );
          })
          .join("") +
        `</xdr:wsDr>`;

  const colsXml = COLUMNS.slice(0, colCount)
    .map(
      (col, i) =>
        `<col min="${i + 1}" max="${i + 1}" width="${col.width}" customWidth="1"/>`,
    )
    .join("");

  const sheetXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>` +
    `<dimension ref="A1:${lastCol}${lastRow}"/>` +
    `<sheetViews><sheetView workbookViewId="0" rightToLeft="1" showGridLines="0">` +
    `<pane ySplit="${HEADER_ROW}" topLeftCell="A${FIRST_DATA_ROW}" activePane="bottomLeft" state="frozen"/>` +
    `<selection pane="bottomLeft" activeCell="A${FIRST_DATA_ROW}" sqref="A${FIRST_DATA_ROW}"/>` +
    `</sheetView></sheetViews>` +
    `<sheetFormatPr defaultRowHeight="15"/>` +
    `<cols>${colsXml}</cols>` +
    `<sheetData>${rowsXml.join("")}</sheetData>` +
    (data.rows.length > 0
      ? `<autoFilter ref="A${HEADER_ROW}:${lastCol}${lastDataRow}"/>`
      : "") +
    `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` +
    `<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>` +
    `<pageMargins left="0.35" right="0.35" top="0.45" bottom="0.45" header="0.25" footer="0.25"/>` +
    `<headerFooter><oddFooter><C>&amp;P / &amp;N</C></oddFooter></headerFooter>` +
    (drawingXml ? `<drawing r:id="rId1"/>` : "") +
    `</worksheet>`;

  const quotedSheet = `'${SHEET_NAME.replace(/'/g, "''")}'`;
  const workbookXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheets><sheet name="${esc(SHEET_NAME)}" sheetId="1" r:id="rId1"/></sheets>` +
    `<definedNames>` +
    `<definedName name="_xlnm.Print_Titles" localSheetId="0">${quotedSheet}!$${HEADER_ROW}:$${HEADER_ROW}</definedName>` +
    `<definedName name="_xlnm.Print_Area" localSheetId="0">${quotedSheet}!$A$1:$${lastCol}$${lastRow}</definedName>` +
    `</definedNames>` +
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
    `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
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
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `</Relationships>`;

  const iso = data.exportedAt.toISOString().replace(/\.\d+Z$/, "Z");
  const coreProps =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    `<dc:title>${esc(SHEET_NAME)}${data.schoolName ? ` — ${esc(data.schoolName)}` : ""}</dc:title>` +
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
    { name: "xl/worksheets/sheet1.xml", bytes: encoder.encode(sheetXml) },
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
