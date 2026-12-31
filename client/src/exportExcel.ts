// Excel export for «نموذج أعمال المدرسة» — template fill, not generation.
//
// The user supplied his approved workbook and asked that every export be
// that same file with the data entered into its variable cells
// («اعتمد النموذج نفسه … كل مره تدخل فيه البيانات بالخلايا المتغيرة»).
// So this module never builds a workbook from scratch: it opens the
// embedded template (`templateWorkbook.ts`, base64 text byte-for-byte
// identical to the user's file), writes only
// the variable cells, and re-zips it. Every part it does not need to
// touch (styles, theme, workbook structure, print setup, merges) is
// carried over with its original compressed bytes unchanged, so the
// formatting the user approved cannot drift.
//
// Template map (inspected from the file itself):
//   one sheet «نموذج العمل» (RTL), title row 1, labels row 2,
//   school values row 3 — A3 name, B3:C3 ministry number, D3:E3 zone,
//   F3:H3 district — grand total in G5 beside F5 «المجموع», header
//   row 6 (A البند, B تصنيف الأعمال, C الوحدة, D الكمية,
//   E صور الأعمال, F سعر الوحدة, G الإجمالي, H التفاصيل), and 50
//   pre-formatted item rows 7..56. Item rows beyond 56 clone the
//   template's alternating row styles; a row only grows taller than
//   the template height when its description or photos need the room,
//   so no text or photo is ever clipped. At most 5 photos per item
//   are embedded in column E («صور الأعمال») as TwoCellAnchors (Move
//   and Size with Cells), arranged 1 / 2 / 2+1 / 2×2 / 3+2 with the
//   row height expanding automatically as the photo count grows.

import { TEMPLATE_XLSX_BASE64 } from "./templateWorkbook";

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
  /** Attached photos, at most MAX_PHOTOS_PER_ITEM; every one is
   *  embedded in column E. */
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

export const XLSX_MIME =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

// ------------------------------------------------------------- utilities

function esc(text: string): string {
  return text
    // Strip characters XML 1.0 forbids (control chars other than
    // tab/newline/CR, U+FFFE/U+FFFF, lone surrogates): Excel refuses
    // the whole workbook over a single one.
    .replace(
      // eslint-disable-next-line no-control-regex
      /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g,
      "",
    )
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function unesc(text: string): string {
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) =>
      String.fromCodePoint(parseInt(hex, 16)),
    )
    .replace(/&#(\d+);/g, (_, dec: string) =>
      String.fromCodePoint(parseInt(dec, 10)),
    )
    .replace(/&amp;/g, "&");
}

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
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

// ------------------------------------------------- DEFLATE (RFC 1951)
//
// The template parts are DEFLATE-compressed inside the .xlsx zip, and
// the filled parts are written back compressed the same way Excel
// writes them. Browsers expose no synchronous zlib, so inflate and
// deflate are implemented here directly; both are verified against
// reference zlib output in the export tests.

const LENGTH_BASE = [
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59,
  67, 83, 99, 115, 131, 163, 195, 227, 258,
];
const LENGTH_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5,
  5, 5, 5, 0,
];
const DIST_BASE = [
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513,
  769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577,
];
const DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10,
  11, 11, 12, 12, 13, 13,
];
const CLEN_ORDER = [
  16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15,
];

interface Huffman {
  /** counts[len] = number of codes of that length (len 0 unused). */
  counts: Uint16Array;
  /** Symbols sorted by (length, symbol), canonical order. */
  symbols: Uint16Array;
}

function buildHuffman(lengths: ArrayLike<number>): Huffman {
  const counts = new Uint16Array(16);
  for (let i = 0; i < lengths.length; i += 1) {
    const len = lengths[i] ?? 0;
    counts[len] = (counts[len] ?? 0) + 1;
  }
  counts[0] = 0;
  const offsets = new Uint16Array(16);
  for (let len = 1; len < 16; len += 1) {
    offsets[len] = (offsets[len - 1] ?? 0) + (counts[len - 1] ?? 0);
  }
  const total = (offsets[15] ?? 0) + (counts[15] ?? 0);
  const symbols = new Uint16Array(total);
  for (let symbol = 0; symbol < lengths.length; symbol += 1) {
    const len = lengths[symbol] ?? 0;
    if (len !== 0) {
      symbols[offsets[len] ?? 0] = symbol;
      offsets[len] = (offsets[len] ?? 0) + 1;
    }
  }
  return { counts, symbols };
}

class BitReader {
  private pos = 0;
  private bitBuffer = 0;
  private bitCount = 0;

  constructor(private readonly bytes: Uint8Array) {}

  bits(need: number): number {
    while (this.bitCount < need) {
      this.bitBuffer |= (this.bytes[this.pos] ?? 0) << this.bitCount;
      this.pos += 1;
      this.bitCount += 8;
    }
    const value = this.bitBuffer & ((1 << need) - 1);
    this.bitBuffer >>>= need;
    this.bitCount -= need;
    return value;
  }

  alignToByte(): void {
    const drop = this.bitCount % 8;
    this.bitBuffer >>>= drop;
    this.bitCount -= drop;
  }

  byte(): number {
    // Only called right after alignToByte, when whole bytes remain
    // buffered or unread.
    if (this.bitCount >= 8) {
      const value = this.bitBuffer & 0xff;
      this.bitBuffer >>>= 8;
      this.bitCount -= 8;
      return value;
    }
    const value = this.bytes[this.pos] ?? 0;
    this.pos += 1;
    return value;
  }

  decode(huffman: Huffman): number {
    let code = 0;
    let first = 0;
    let index = 0;
    for (let len = 1; len <= 15; len += 1) {
      code |= this.bits(1);
      const count = huffman.counts[len] ?? 0;
      if (code - first < count) {
        return huffman.symbols[index + (code - first)] ?? 0;
      }
      index += count;
      first = (first + count) << 1;
      code <<= 1;
    }
    throw new Error("invalid deflate code");
  }
}

function inflateRaw(bytes: Uint8Array, expectedSize: number): Uint8Array {
  const reader = new BitReader(bytes);
  const out = new Uint8Array(expectedSize);
  let outPos = 0;
  for (;;) {
    const finalBlock = reader.bits(1);
    const blockType = reader.bits(2);
    if (blockType === 0) {
      reader.alignToByte();
      const len = reader.byte() | (reader.byte() << 8);
      reader.byte();
      reader.byte(); // NLEN, complement of LEN
      for (let i = 0; i < len; i += 1) {
        out[outPos] = reader.byte();
        outPos += 1;
      }
    } else {
      let litHuffman: Huffman;
      let distHuffman: Huffman;
      if (blockType === 1) {
        const litLengths = new Uint8Array(288);
        litLengths.fill(8, 0, 144);
        litLengths.fill(9, 144, 256);
        litLengths.fill(7, 256, 280);
        litLengths.fill(8, 280, 288);
        litHuffman = buildHuffman(litLengths);
        distHuffman = buildHuffman(new Uint8Array(30).fill(5));
      } else if (blockType === 2) {
        const hlit = reader.bits(5) + 257;
        const hdist = reader.bits(5) + 1;
        const hclen = reader.bits(4) + 4;
        const clenLengths = new Uint8Array(19);
        for (let i = 0; i < hclen; i += 1) {
          clenLengths[CLEN_ORDER[i] ?? 0] = reader.bits(3);
        }
        const clenHuffman = buildHuffman(clenLengths);
        const lengths = new Uint8Array(hlit + hdist);
        let i = 0;
        while (i < lengths.length) {
          const symbol = reader.decode(clenHuffman);
          if (symbol < 16) {
            lengths[i] = symbol;
            i += 1;
          } else if (symbol === 16) {
            const repeat = 3 + reader.bits(2);
            const previous = lengths[i - 1] ?? 0;
            for (let k = 0; k < repeat; k += 1) {
              lengths[i] = previous;
              i += 1;
            }
          } else if (symbol === 17) {
            i += 3 + reader.bits(3);
          } else {
            i += 11 + reader.bits(7);
          }
        }
        litHuffman = buildHuffman(lengths.subarray(0, hlit));
        distHuffman = buildHuffman(lengths.subarray(hlit));
      } else {
        throw new Error("invalid deflate block type");
      }
      for (;;) {
        const symbol = reader.decode(litHuffman);
        if (symbol < 256) {
          out[outPos] = symbol;
          outPos += 1;
        } else if (symbol === 256) {
          break;
        } else {
          const lengthIndex = symbol - 257;
          const length =
            (LENGTH_BASE[lengthIndex] ?? 0) +
            reader.bits(LENGTH_EXTRA[lengthIndex] ?? 0);
          const distSymbol = reader.decode(distHuffman);
          const distance =
            (DIST_BASE[distSymbol] ?? 0) +
            reader.bits(DIST_EXTRA[distSymbol] ?? 0);
          let from = outPos - distance;
          for (let k = 0; k < length; k += 1) {
            out[outPos] = out[from] ?? 0;
            outPos += 1;
            from += 1;
          }
        }
      }
    }
    if (finalBlock === 1) break;
  }
  return out.subarray(0, outPos);
}

class BitWriter {
  private readonly out: number[] = [];
  private bitBuffer = 0;
  private bitCount = 0;

  /** Writes `value` in `need` bits, least-significant bit first. */
  bits(value: number, need: number): void {
    this.bitBuffer |= value << this.bitCount;
    this.bitCount += need;
    while (this.bitCount >= 8) {
      this.out.push(this.bitBuffer & 0xff);
      this.bitBuffer >>>= 8;
      this.bitCount -= 8;
    }
  }

  /** Writes a Huffman code, which DEFLATE stores most-significant first. */
  code(code: number, length: number): void {
    let reversed = 0;
    for (let i = 0; i < length; i += 1) {
      reversed = (reversed << 1) | ((code >>> i) & 1);
    }
    this.bits(reversed, length);
  }

  finish(): Uint8Array {
    if (this.bitCount > 0) {
      this.out.push(this.bitBuffer & 0xff);
      this.bitBuffer = 0;
      this.bitCount = 0;
    }
    return Uint8Array.from(this.out);
  }
}

/** Canonical Huffman codes for the given code lengths. */
function canonicalCodes(lengths: ArrayLike<number>): {
  codes: Uint16Array;
  lengths: Uint8Array;
} {
  const counts = new Uint16Array(16);
  for (let i = 0; i < lengths.length; i += 1) {
    const len = lengths[i] ?? 0;
    if (len !== 0) counts[len] = (counts[len] ?? 0) + 1;
  }
  const nextCode = new Uint16Array(16);
  let code = 0;
  for (let len = 1; len < 16; len += 1) {
    code = (code + (counts[len - 1] ?? 0)) << 1;
    nextCode[len] = code;
  }
  const codes = new Uint16Array(lengths.length);
  const lens = new Uint8Array(lengths.length);
  for (let symbol = 0; symbol < lengths.length; symbol += 1) {
    const len = lengths[symbol] ?? 0;
    lens[symbol] = len;
    if (len !== 0) {
      codes[symbol] = nextCode[len] ?? 0;
      nextCode[len] = (nextCode[len] ?? 0) + 1;
    }
  }
  return { codes, lengths: lens };
}

const FIXED_LIT = (() => {
  const lengths = new Uint8Array(288);
  lengths.fill(8, 0, 144);
  lengths.fill(9, 144, 256);
  lengths.fill(7, 256, 280);
  lengths.fill(8, 280, 288);
  return canonicalCodes(lengths);
})();
const FIXED_DIST = canonicalCodes(new Uint8Array(30).fill(5));

function lengthSymbol(length: number): {
  symbol: number;
  extraValue: number;
  extraBits: number;
} {
  // 258 is symbol 285 with no extra bits; 257..284 cover the rest.
  if (length === 258) return { symbol: 285, extraValue: 0, extraBits: 0 };
  let index = LENGTH_BASE.length - 2;
  while (index > 0 && (LENGTH_BASE[index] ?? 0) > length) index -= 1;
  return {
    symbol: 257 + index,
    extraValue: length - (LENGTH_BASE[index] ?? 0),
    extraBits: LENGTH_EXTRA[index] ?? 0,
  };
}

function distSymbol(distance: number): {
  symbol: number;
  extraValue: number;
  extraBits: number;
} {
  let index = DIST_BASE.length - 1;
  while (index > 0 && (DIST_BASE[index] ?? 0) > distance) index -= 1;
  return {
    symbol: index,
    extraValue: distance - (DIST_BASE[index] ?? 0),
    extraBits: DIST_EXTRA[index] ?? 0,
  };
}

/** Fixed-Huffman DEFLATE with hash-chain LZ77 matching. */
function deflateRaw(bytes: Uint8Array): Uint8Array {
  const writer = new BitWriter();
  writer.bits(1, 1); // final block
  writer.bits(1, 2); // fixed Huffman
  const n = bytes.length;
  const HASH_BITS = 15;
  const head = new Int32Array(1 << HASH_BITS).fill(-1);
  const prev = new Int32Array(Math.max(1, n)).fill(-1);
  const hashAt = (i: number): number =>
    (((bytes[i] ?? 0) << 10) ^
      ((bytes[i + 1] ?? 0) << 5) ^
      (bytes[i + 2] ?? 0)) &
    ((1 << HASH_BITS) - 1);
  const insert = (i: number): void => {
    if (i + 2 >= n) return;
    const hash = hashAt(i);
    prev[i] = head[hash] ?? -1;
    head[hash] = i;
  };
  let i = 0;
  while (i < n) {
    let bestLength = 0;
    let bestDistance = 0;
    if (i + 2 < n) {
      let candidate = head[hashAt(i)] ?? -1;
      let chain = 0;
      while (candidate >= 0 && i - candidate <= 32768 && chain < 128) {
        const maxLength = Math.min(258, n - i);
        let length = 0;
        while (
          length < maxLength &&
          bytes[candidate + length] === bytes[i + length]
        ) {
          length += 1;
        }
        if (length > bestLength) {
          bestLength = length;
          bestDistance = i - candidate;
          if (length >= 258) break;
        }
        candidate = prev[candidate] ?? -1;
        chain += 1;
      }
    }
    if (bestLength >= 3) {
      const len = lengthSymbol(bestLength);
      writer.code(FIXED_LIT.codes[len.symbol] ?? 0, FIXED_LIT.lengths[len.symbol] ?? 0);
      if (len.extraBits > 0) writer.bits(len.extraValue, len.extraBits);
      const dist = distSymbol(bestDistance);
      writer.code(
        FIXED_DIST.codes[dist.symbol] ?? 0,
        FIXED_DIST.lengths[dist.symbol] ?? 0,
      );
      if (dist.extraBits > 0) writer.bits(dist.extraValue, dist.extraBits);
      for (let k = 0; k < bestLength; k += 1) insert(i + k);
      i += bestLength;
    } else {
      const literal = bytes[i] ?? 0;
      writer.code(FIXED_LIT.codes[literal] ?? 0, FIXED_LIT.lengths[literal] ?? 0);
      insert(i);
      i += 1;
    }
  }
  writer.code(FIXED_LIT.codes[256] ?? 0, FIXED_LIT.lengths[256] ?? 0);
  return writer.finish();
}

// ------------------------------------------------------------------- zip

interface ZipPart {
  name: string;
  method: number;
  crc: number;
  /** Compressed bytes exactly as stored in the archive. */
  compressed: Uint8Array;
  uncompressedSize: number;
}

function readZip(bytes: Uint8Array): ZipPart[] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  // End of central directory: scan back for its signature.
  let eocd = -1;
  for (let i = bytes.length - 22; i >= 0; i -= 1) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("template is not a zip archive");
  const count = view.getUint16(eocd + 10, true);
  let pos = view.getUint32(eocd + 16, true);
  const decoder = new TextDecoder();
  const parts: ZipPart[] = [];
  for (let entry = 0; entry < count; entry += 1) {
    if (view.getUint32(pos, true) !== 0x02014b50) {
      throw new Error("template central directory is unreadable");
    }
    const method = view.getUint16(pos + 10, true);
    const crc = view.getUint32(pos + 16, true);
    const compressedSize = view.getUint32(pos + 20, true);
    const uncompressedSize = view.getUint32(pos + 24, true);
    const nameLength = view.getUint16(pos + 28, true);
    const extraLength = view.getUint16(pos + 30, true);
    const commentLength = view.getUint16(pos + 32, true);
    const localOffset = view.getUint32(pos + 42, true);
    const name = decoder.decode(
      bytes.subarray(pos + 46, pos + 46 + nameLength),
    );
    const localNameLength = view.getUint16(localOffset + 26, true);
    const localExtraLength = view.getUint16(localOffset + 28, true);
    const dataStart = localOffset + 30 + localNameLength + localExtraLength;
    parts.push({
      name,
      method,
      crc,
      compressed: bytes.slice(dataStart, dataStart + compressedSize),
      uncompressedSize,
    });
    pos += 46 + nameLength + extraLength + commentLength;
  }
  return parts;
}

function partBytes(part: ZipPart): Uint8Array {
  if (part.method === 0) return part.compressed;
  if (part.method === 8) {
    return inflateRaw(part.compressed, part.uncompressedSize);
  }
  throw new Error(`unsupported zip method ${part.method} in template`);
}

/** A part ready to write: either carried over untouched or new content. */
interface OutPart {
  name: string;
  method: number;
  crc: number;
  compressed: Uint8Array;
  uncompressedSize: number;
}

function carriedOver(part: ZipPart): OutPart {
  return { ...part };
}

function newPart(name: string, bytes: Uint8Array): OutPart {
  const deflated = deflateRaw(bytes);
  const useDeflate = deflated.length < bytes.length;
  return {
    name,
    method: useDeflate ? 8 : 0,
    crc: crc32(bytes),
    compressed: useDeflate ? deflated : bytes,
    uncompressedSize: bytes.length,
  };
}

function writeZip(parts: OutPart[], when: Date): Uint8Array {
  const encoder = new TextEncoder();
  const dosTime =
    ((when.getHours() & 0x1f) << 11) |
    ((when.getMinutes() & 0x3f) << 5) |
    ((Math.floor(when.getSeconds() / 2)) & 0x1f);
  const dosDate =
    (((Math.max(1980, when.getFullYear()) - 1980) & 0x7f) << 9) |
    (((when.getMonth() + 1) & 0x0f) << 5) |
    (when.getDate() & 0x1f);
  const chunks: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;
  for (const part of parts) {
    const nameBytes = encoder.encode(part.name);
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true); // version needed
    local.setUint16(6, 0x0800, true); // UTF-8 names
    local.setUint16(8, part.method, true);
    local.setUint16(10, dosTime, true);
    local.setUint16(12, dosDate, true);
    local.setUint32(14, part.crc, true);
    local.setUint32(18, part.compressed.length, true);
    local.setUint32(22, part.uncompressedSize, true);
    local.setUint16(26, nameBytes.length, true);
    chunks.push(new Uint8Array(local.buffer), nameBytes, part.compressed);

    const header = new DataView(new ArrayBuffer(46));
    header.setUint32(0, 0x02014b50, true);
    header.setUint16(4, 20, true); // version made by
    header.setUint16(6, 20, true); // version needed
    header.setUint16(8, 0x0800, true);
    header.setUint16(10, part.method, true);
    header.setUint16(12, dosTime, true);
    header.setUint16(14, dosDate, true);
    header.setUint32(16, part.crc, true);
    header.setUint32(20, part.compressed.length, true);
    header.setUint32(24, part.uncompressedSize, true);
    header.setUint16(28, nameBytes.length, true);
    header.setUint32(42, offset, true);
    central.push(new Uint8Array(header.buffer), nameBytes);

    offset += 30 + nameBytes.length + part.compressed.length;
  }
  const centralSize = central.reduce((sum, chunk) => sum + chunk.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, parts.length, true);
  end.setUint16(10, parts.length, true);
  end.setUint32(12, centralSize, true);
  end.setUint32(16, offset, true);
  const all = [...chunks, ...central, new Uint8Array(end.buffer)];
  const total = all.reduce((sum, chunk) => sum + chunk.length, 0);
  const out = new Uint8Array(total);
  let pos = 0;
  for (const chunk of all) {
    out.set(chunk, pos);
    pos += chunk.length;
  }
  return out;
}

// ------------------------------------------------------- template fill

const FIRST_DATA_ROW = 7;
const TEMPLATE_LAST_ROW = 56;
const TEMPLATE_ROW_HEIGHT_PT = 112.95;
/** Style ids of a template item row, columns A..H, by row parity. */
const ODD_ROW_STYLES = [2, 3, 3, 3, 3, 6, 7, 2];
const EVEN_ROW_STYLES = [4, 5, 5, 5, 5, 8, 9, 4];
const COLUMNS = ["A", "B", "C", "D", "E", "F", "G", "H"];
/** Template row heights (pt) above the item rows, rows 1..6. */
const HEAD_ROW_HEIGHTS_PT = [69, 71.4, 52.2, 13.2, 24, 28.95];
/** Rendered pixel widths of template columns A..E (Arial 11 metrics). */
const COLUMN_PX = [217, 126, 77, 84, 369];
const EMU_PER_PX = 9525;

class TemplateStrings {
  private readonly ids = new Map<string, number>();
  private readonly added: string[] = [];
  private readonly baseCount: number;
  private readonly baseUnique: number;
  private refsAdded = 0;

  constructor(private readonly originalXml: string) {
    const head = /<sst[^>]*\bcount="(\d+)"[^>]*\buniqueCount="(\d+)"/.exec(
      originalXml,
    );
    this.baseCount = head ? parseInt(head[1] ?? "0", 10) : 0;
    this.baseUnique = head ? parseInt(head[2] ?? "0", 10) : 0;
    let index = 0;
    for (const si of originalXml.matchAll(/<si>([\s\S]*?)<\/si>/g)) {
      const text = [...(si[1] ?? "").matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)]
        .map((t) => unesc(t[1] ?? ""))
        .join("");
      if (!this.ids.has(text)) this.ids.set(text, index);
      index += 1;
    }
  }

  intern(text: string): number {
    this.refsAdded += 1;
    const existing = this.ids.get(text);
    if (existing !== undefined) return existing;
    const id = this.baseUnique + this.added.length;
    this.ids.set(text, id);
    this.added.push(text);
    return id;
  }

  xml(): string {
    if (this.added.length === 0 && this.refsAdded === 0) {
      return this.originalXml;
    }
    const addedXml = this.added
      .map((text) => {
        const preserve = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : "";
        return `<si><t${preserve}>${esc(text)}</t></si>`;
      })
      .join("");
    return this.originalXml
      .replace(
        /(<sst[^>]*\bcount=")\d+("[^>]*\buniqueCount=")\d+(")/,
        `$1${this.baseCount + this.refsAdded}$2${this.baseUnique + this.added.length}$3`,
      )
      .replace("</sst>", `${addedXml}</sst>`);
  }
}

/**
 * Rewrites one existing template cell, keeping its style id exactly as
 * the template has it. `inner === null` leaves the cell blank.
 */
function setCell(
  sheetXml: string,
  ref: string,
  type: "s" | null,
  inner: string | null,
): string {
  const pattern = new RegExp(`<c r="${ref}"([^>]*?)(/>|>[\\s\\S]*?</c>)`);
  const match = pattern.exec(sheetXml);
  if (!match) {
    throw new Error(`خلية ${ref} غير موجودة في نموذج Excel المعتمد`);
  }
  const style = / s="(\d+)"/.exec(match[1] ?? "")?.[1];
  const styleAttr = style === undefined ? "" : ` s="${style}"`;
  const typeAttr = type === null ? "" : ` t="${type}"`;
  const cell =
    inner === null
      ? `<c r="${ref}"${styleAttr}/>`
      : `<c r="${ref}"${styleAttr}${typeAttr}>${inner}</c>`;
  return (
    sheetXml.slice(0, match.index) +
    cell +
    sheetXml.slice(match.index + match[0].length)
  );
}

function setTextCell(
  sheetXml: string,
  strings: TemplateStrings,
  ref: string,
  text: string,
): string {
  if (text === "") return setCell(sheetXml, ref, null, null);
  return setCell(sheetXml, ref, "s", `<v>${strings.intern(text)}</v>`);
}

function setNumberCell(
  sheetXml: string,
  ref: string,
  value: number | null,
): string {
  if (value === null || !Number.isFinite(value)) {
    return setCell(sheetXml, ref, null, null);
  }
  return setCell(sheetXml, ref, null, `<v>${String(value)}</v>`);
}

function setFormulaCell(
  sheetXml: string,
  ref: string,
  formula: string,
  cachedValue: number,
): string {
  return setCell(
    sheetXml,
    ref,
    null,
    `<f>${formula}</f><v>${String(cachedValue)}</v>`,
  );
}

/** Wrapped-line estimate for a template column, chars per line given. */
function wrappedLines(text: string, charsPerLine: number): number {
  return text
    .split("\n")
    .reduce(
      (sum, line) => sum + Math.max(1, Math.ceil(line.length / charsPerLine)),
      0,
    );
}

interface PhotoPlacement {
  row: number;
  photo: ExcelPhoto;
  x: number;
  y: number;
  width: number;
  height: number;
}

/** Hard cap the user asked for: at most 5 photos per item. */
export const MAX_PHOTOS_PER_ITEM = 5;

/**
 * How 1..5 photos arrange inside column E («صور الأعمال») and how tall
 * each photo row wants to be. The row grows automatically with the
 * count — 1 large photo, 2 side by side, 3 as 2+1, 4 as 2×2, 5 as
 * 3+2 — so photos stay big and readable instead of shrinking into one
 * strip, and every photo keeps its aspect ratio (fit + center in its
 * slot, never cropped or stretched). First photo sits rightmost,
 * matching the sheet's RTL reading order; a short last row centers.
 */
function photoLayout(count: number): {
  rows: number[];
  slotHeightPx: number;
} {
  switch (Math.min(count, MAX_PHOTOS_PER_ITEM)) {
    case 1:
      return { rows: [1], slotHeightPx: 176 };
    case 2:
      return { rows: [2], slotHeightPx: 176 };
    case 3:
      return { rows: [2, 1], slotHeightPx: 118 };
    case 4:
      return { rows: [2, 2], slotHeightPx: 140 };
    case 5:
      return { rows: [3, 2], slotHeightPx: 140 };
    default:
      return { rows: [], slotHeightPx: 0 };
  }
}

const PHOTO_PAD_PX = 5;
const PHOTO_GAP_PX = 6;

export function buildXlsx(data: ExcelFormData): Uint8Array {
  const templateParts = readZip(base64ToBytes(TEMPLATE_XLSX_BASE64));
  const byName = new Map(templateParts.map((part) => [part.name, part]));
  const decoder = new TextDecoder();
  const encoder = new TextEncoder();
  const textPart = (name: string): string => {
    const part = byName.get(name);
    if (!part) throw new Error(`جزء ${name} غير موجود في نموذج Excel المعتمد`);
    return decoder.decode(partBytes(part));
  };

  let sheetXml = textPart("xl/worksheets/sheet1.xml");
  const strings = new TemplateStrings(textPart("xl/sharedStrings.xml"));
  if (
    !sheetXml.includes('<c r="A3"') ||
    !sheetXml.includes('<c r="G5"') ||
    !sheetXml.includes("<mergeCells")
  ) {
    throw new Error("بنية نموذج Excel المعتمد غير متوقعة، تعذّر التصدير");
  }

  const lastDataRow = FIRST_DATA_ROW + data.rows.length - 1;
  const rowHeightsPt = new Map<number, number>();
  HEAD_ROW_HEIGHTS_PT.forEach((height, i) => rowHeightsPt.set(i + 1, height));
  for (let r = FIRST_DATA_ROW; r <= Math.max(TEMPLATE_LAST_ROW, lastDataRow); r += 1) {
    rowHeightsPt.set(r, TEMPLATE_ROW_HEIGHT_PT);
  }

  // Item rows past the template's 50 clone its alternating row styles.
  if (lastDataRow > TEMPLATE_LAST_ROW) {
    let extraRows = "";
    for (let r = TEMPLATE_LAST_ROW + 1; r <= lastDataRow; r += 1) {
      const styles = r % 2 === 1 ? ODD_ROW_STYLES : EVEN_ROW_STYLES;
      const cells = COLUMNS.map(
        (col, i) => `<c r="${col}${r}" s="${styles[i] ?? 3}"/>`,
      ).join("");
      extraRows +=
        `<row r="${r}" spans="1:8" ht="${TEMPLATE_ROW_HEIGHT_PT}" ` +
        `customHeight="1" x14ac:dyDescent="0.25">${cells}</row>`;
    }
    sheetXml = sheetXml.replace("</sheetData>", `${extraRows}</sheetData>`);
    sheetXml = sheetXml.replace(
      /<dimension ref="A1:H\d+"\/>/,
      `<dimension ref="A1:H${lastDataRow}"/>`,
    );
  }

  // School fields, row 3 (merged B3:C3, D3:E3, F3:H3 in the template).
  sheetXml = setTextCell(sheetXml, strings, "A3", data.schoolName);
  sheetXml = setTextCell(sheetXml, strings, "B3", data.ministryNumber);
  sheetXml = setTextCell(sheetXml, strings, "D3", data.zone);
  sheetXml = setTextCell(sheetXml, strings, "F3", data.district);

  // Item rows.
  const placements: PhotoPlacement[] = [];
  const media: { name: string; bytes: Uint8Array }[] = [];
  let grandTotal = 0;
  data.rows.forEach((row, i) => {
    const r = FIRST_DATA_ROW + i;
    const lineTotal =
      row.quantity !== null && row.unitPrice !== null
        ? row.quantity * row.unitPrice
        : null;
    if (lineTotal !== null) grandTotal += lineTotal;
    const details =
      `المصدر: ${row.sourceLabel}` +
      (row.itemNumber
        ? ` | رقم البند: ${row.itemNumber}`
        : " | بدون رقم في الشيت") +
      (row.heading ? " | عنوان رئيسي" : "") +
      (row.photoCount > 0 ? ` | عدد الصور: ${row.photoCount}` : "");

    sheetXml = setTextCell(sheetXml, strings, `A${r}`, row.description);
    sheetXml = setTextCell(sheetXml, strings, `B${r}`, row.category);
    sheetXml = setTextCell(sheetXml, strings, `C${r}`, row.unit ?? "");
    sheetXml = setNumberCell(sheetXml, `D${r}`, row.quantity);
    // E stays blank; photos anchor over it below.
    sheetXml = setNumberCell(sheetXml, `F${r}`, row.unitPrice);
    sheetXml =
      lineTotal === null
        ? setCell(sheetXml, `G${r}`, null, null)
        : setFormulaCell(
            sheetXml,
            `G${r}`,
            `IF(OR(D${r}="",F${r}=""),"",D${r}*F${r})`,
            lineTotal,
          );
    sheetXml = setTextCell(sheetXml, strings, `H${r}`, details);

    // Grow the row only when the description or the photo layout needs
    // more than the template height; never shrink it. With photos the
    // height expands automatically as the count grows (photoLayout).
    const photos = row.photos.slice(0, MAX_PHOTOS_PER_ITEM);
    const layout = photoLayout(photos.length);
    const photoAreaPx =
      layout.rows.length === 0
        ? 0
        : PHOTO_PAD_PX * 2 +
          layout.rows.length * layout.slotHeightPx +
          (layout.rows.length - 1) * PHOTO_GAP_PX;
    const heightPt = Math.max(
      TEMPLATE_ROW_HEIGHT_PT,
      wrappedLines(row.description, 30) * 15 + 8,
      wrappedLines(details, 62) * 15 + 8,
      photoAreaPx * 0.75,
    );
    if (heightPt > TEMPLATE_ROW_HEIGHT_PT) {
      rowHeightsPt.set(r, heightPt);
      const rowPattern = new RegExp(`(<row r="${r}"[^>]*\\bht=")[\\d.]+(")`);
      sheetXml = sheetXml.replace(rowPattern, `$1${heightPt}$2`);
    }

    // Photos: aspect-fitted and centered in their slots inside column
    // E only — never spilling into neighbouring columns or rows, never
    // cropped or stretched. If the description made the row taller
    // than the photo area, slots stretch to fill it. Slots are laid
    // out left-to-right in anchor coordinates because Excel/LibreOffice
    // mirror drawings on an RTL sheet, which puts the first photo
    // rightmost on screen (RTL reading order); a short last row is
    // centered either way.
    const cellWidthPx = COLUMN_PX[4] ?? 369;
    const cellHeightPx = (rowHeightsPt.get(r) ?? TEMPLATE_ROW_HEIGHT_PT) / 0.75;
    const maxCols = Math.max(1, ...layout.rows);
    const slotWidth =
      (cellWidthPx - PHOTO_PAD_PX * 2 - (maxCols - 1) * PHOTO_GAP_PX) /
      maxCols;
    const slotHeight =
      layout.rows.length === 0
        ? 0
        : (cellHeightPx -
            PHOTO_PAD_PX * 2 -
            (layout.rows.length - 1) * PHOTO_GAP_PX) /
          layout.rows.length;
    let photoIndex = 0;
    layout.rows.forEach((countInRow, slotRow) => {
      const rowWidthPx =
        countInRow * slotWidth + (countInRow - 1) * PHOTO_GAP_PX;
      const rowStartX = (cellWidthPx - rowWidthPx) / 2;
      for (let slotCol = 0; slotCol < countInRow; slotCol += 1) {
        const photo = photos[photoIndex];
        photoIndex += 1;
        if (!photo) continue;
        const scale = Math.min(
          slotWidth / Math.max(1, photo.width),
          slotHeight / Math.max(1, photo.height),
          1.5,
        );
        const width = Math.max(1, photo.width * scale);
        const height = Math.max(1, photo.height * scale);
        const slotX = rowStartX + slotCol * (slotWidth + PHOTO_GAP_PX);
        const slotY =
          PHOTO_PAD_PX + slotRow * (slotHeight + PHOTO_GAP_PX);
        placements.push({
          row: r,
          photo,
          x: slotX + (slotWidth - width) / 2,
          y: slotY + (slotHeight - height) / 2,
          width,
          height,
        });
        media.push({
          name: `xl/media/image${media.length + 1}.jpeg`,
          bytes: base64ToBytes(photo.dataBase64),
        });
      }
    });
  });

  // Grand total in G5, summing the template's item range (extended
  // when there are more rows than the template carries).
  const sumLastRow = Math.max(TEMPLATE_LAST_ROW, lastDataRow);
  sheetXml = setFormulaCell(
    sheetXml,
    "G5",
    `SUM(G${FIRST_DATA_ROW}:G${sumLastRow})`,
    grandTotal,
  );

  const modified = new Map<string, Uint8Array>();
  const added: OutPart[] = [];

  if (placements.length > 0) {
    const emu = (px: number) => Math.round(px * EMU_PER_PX);
    const leftOfE = COLUMN_PX.slice(0, 4).reduce((sum, w) => sum + w, 0);
    const anchors = placements
      .map((placement, idx) => {
        let topPt = 0;
        for (let r = 1; r < placement.row; r += 1) {
          topPt += rowHeightsPt.get(r) ?? TEMPLATE_ROW_HEIGHT_PT;
        }
        const offX = emu(leftOfE + placement.x);
        const offY = Math.round(topPt * 12700) + emu(placement.y);
        return (
          `<xdr:twoCellAnchor editAs="twoCell">` +
          `<xdr:from><xdr:col>4</xdr:col><xdr:colOff>${emu(placement.x)}</xdr:colOff>` +
          `<xdr:row>${placement.row - 1}</xdr:row><xdr:rowOff>${emu(placement.y)}</xdr:rowOff></xdr:from>` +
          `<xdr:to><xdr:col>4</xdr:col><xdr:colOff>${emu(placement.x + placement.width)}</xdr:colOff>` +
          `<xdr:row>${placement.row - 1}</xdr:row><xdr:rowOff>${emu(placement.y + placement.height)}</xdr:rowOff></xdr:to>` +
          `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${idx + 2}" name="photo-${idx + 1}"/>` +
          `<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
          `<xdr:blipFill><a:blip r:embed="rId${idx + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
          `<xdr:spPr><a:xfrm><a:off x="${offX}" y="${offY}"/>` +
          `<a:ext cx="${emu(placement.width)}" cy="${emu(placement.height)}"/></a:xfrm>` +
          `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>` +
          `<xdr:clientData/></xdr:twoCellAnchor>`
        );
      })
      .join("");
    const drawingXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ` +
      `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
      `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `${anchors}</xdr:wsDr>`;
    // <drawing> follows pageSetup in the worksheet schema sequence.
    sheetXml = sheetXml.replace(
      "</worksheet>",
      `<drawing r:id="rId1"/></worksheet>`,
    );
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
            `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${img.name.split("/").pop() ?? ""}"/>`,
        )
        .join("") +
      `</Relationships>`;
    added.push(
      newPart("xl/worksheets/_rels/sheet1.xml.rels", encoder.encode(sheetRels)),
      newPart("xl/drawings/drawing1.xml", encoder.encode(drawingXml)),
      newPart(
        "xl/drawings/_rels/drawing1.xml.rels",
        encoder.encode(drawingRels),
      ),
      ...media.map((img) => newPart(img.name, img.bytes)),
    );
    const contentTypes = textPart("[Content_Types].xml").replace(
      "</Types>",
      `<Default Extension="jpeg" ContentType="image/jpeg"/>` +
        `<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>` +
        `</Types>`,
    );
    modified.set("[Content_Types].xml", encoder.encode(contentTypes));
  }

  modified.set("xl/worksheets/sheet1.xml", encoder.encode(sheetXml));
  modified.set("xl/sharedStrings.xml", encoder.encode(strings.xml()));

  // Recalculate formulas on open so totals are live even if a cached
  // value ever disagrees; everything else in workbook.xml is the
  // template's own.
  const workbookXml = textPart("xl/workbook.xml").replace(
    /<calcPr([^>]*)\/>/,
    `<calcPr$1 fullCalcOnLoad="1"/>`,
  );
  modified.set("xl/workbook.xml", encoder.encode(workbookXml));

  const iso = data.exportedAt.toISOString().replace(/\.\d+Z$/, "Z");
  const title = data.schoolName
    ? `بنود إصلاحات مدرسة ${data.schoolName}`
    : "بنود إصلاحات المدارس";
  const coreXml = textPart("docProps/core.xml")
    .replace(
      /(<dcterms:modified[^>]*>)[^<]*(<\/dcterms:modified>)/,
      `$1${iso}$2`,
    )
    .replace(
      "</cp:coreProperties>",
      `<dc:title>${esc(title)}</dc:title></cp:coreProperties>`,
    );
  modified.set("docProps/core.xml", encoder.encode(coreXml));

  const outParts: OutPart[] = templateParts.map((part) => {
    const replacement = modified.get(part.name);
    return replacement ? newPart(part.name, replacement) : carriedOver(part);
  });
  outParts.push(...added);
  return writeZip(outParts, data.exportedAt);
}
