// «نموذج أعمال المدرسة» — professional Arabic RTL front-end for the
// user's school work sheet. Search covers all 84 catalog rows: the 49
// contractual items plus every additional IFM row (headings and
// sub-items), each badged by source in results and in the table.

import { useEffect, useMemo, useRef, useState } from "react";
import { useMutation, useQuery, useQueryClient } from "@tanstack/react-query";
import { SafeAreaTopScrim, setFailureNoticeText } from "@hatch/space-sdk/client";
import { actionFields } from "@hatch/space-sdk/fields" with { type: "macro" };
import type { Actions } from "../../server/src/actions";
import { api, type ApiResponse } from "./api";
import { CATALOG, type CatalogItem, type CatalogSource } from "../../server/src/catalog";
import { SCHOOLS, type SchoolOption } from "./schools";
import { buildXlsx, XLSX_MIME, type ExcelPhoto } from "./exportExcel";

const FIELDS = actionFields<typeof Actions>();
const MAX_ITEMS = 200;
/** Hard cap the user asked for: at most 5 photos per item, everywhere —
 *  attach UI, server save, and the Excel «صور الأعمال» column. */
const MAX_PHOTOS_PER_ITEM = 5;

setFailureNoticeText(
  () => "صار خطأ أثناء الحفظ، تحقق من الاتصال وحاول مرة ثانية",
);

type SavedForm = ApiResponse<typeof api, "listForms">["forms"][number];

interface PhotoState {
  key: string;
  id: number | null;
  url: string;
  pending?: { dataBase64: string; mimeType: "image/jpeg"; fileName: string };
  /** Export-ready JPEG made at attach time and kept in state (also after
   *  saving, for this session), so Excel export never has to fetch the
   *  photo back from its URL — that fetch is what failed with
   *  «تعذّرت قراءة 2 صورة» for freshly attached photos. */
  thumb?: ExcelPhoto;
}

interface RowState {
  clientKey: string;
  itemId: number | null;
  catalogId: string;
  source: CatalogSource;
  itemNumber: string | null;
  category: string;
  description: string;
  unit: string | null;
  unitPrice: number | null;
  heading: boolean;
  quantity: string;
  photos: PhotoState[];
}

let keyCounter = 0;
function nextKey(prefix: string): string {
  keyCounter += 1;
  return `${prefix}-${Date.now()}-${keyCounter}`;
}

/** Tolerant Arabic normalization for search: hamza/taa-marbuta/alef-maqsura
 *  variants, diacritics and tatweel all fold together. */
function normalize(text: string): string {
  return text
    .replace(/[ً-ٰٟ]/g, "")
    .replace(/ـ/g, "")
    .replace(/[إأآ]/g, "ا")
    .replace(/ة/g, "ه")
    .replace(/ى/g, "ي")
    .replace(/ؤ/g, "و")
    .replace(/ئ/g, "ي")
    // Square-metre spellings all fold together: the sheet stores «²م»,
    // the UI displays «م²», and users may type «م2» — one canonical form.
    .replace(/²م|م²/g, "م2")
    .replace(/²/g, "2")
    .replace(/[٠-٩]/g, (d) => String("٠١٢٣٤٥٦٧٨٩".indexOf(d)))
    .toLowerCase()
    .trim();
}

const SEARCH_INDEX = CATALOG.map((item) => ({
  item,
  haystack: normalize(
    `${item.description} ${item.category} ${item.number ?? ""} ${item.unit ?? ""}`,
  ),
  descNorm: normalize(item.description),
}));

function searchCatalog(query: string, filter: string): CatalogItem[] {
  const tokens = normalize(query).split(/\s+/).filter(Boolean);
  const pool = SEARCH_INDEX.filter(({ item }) => {
    if (filter === "all") return true;
    if (filter === "contract" || filter === "additional")
      return item.source === filter;
    return item.category === filter;
  });
  if (tokens.length === 0) return pool.map(({ item }) => item);
  // An exact item-number query («24», «1.1») puts the item(s) carrying
  // that exact number first, ahead of partial matches inside texts.
  const exactNumber =
    tokens.length === 1 && /^\d+(\.\d+)?$/.test(tokens[0] ?? "")
      ? tokens[0]
      : null;
  const scored: { item: CatalogItem; score: number }[] = [];
  for (const entry of pool) {
    if (!tokens.every((token) => entry.haystack.includes(token))) continue;
    const first = tokens[0] ?? "";
    const pos = entry.descNorm.indexOf(first);
    const score =
      exactNumber !== null && entry.item.number === exactNumber
        ? -1
        : pos === -1
          ? 9999
          : pos;
    scored.push({ item: entry.item, score });
  }
  scored.sort((a, b) => a.score - b.score);
  return scored.map(({ item }) => item);
}

/** School-name search normalization: the same Arabic folding as item search,
 *  plus Arabic-Indic digits and punctuation, so «الثانويه التاسعه عشر» finds
 *  «الثانوية التاسعة عشر - مسارات» whatever the word order. */
function normalizeSchool(text: string): string {
  return normalize(text)
    .replace(/[٠-٩]/g, (d) => String("٠١٢٣٤٥٦٧٨٩".indexOf(d)))
    .replace(/[^\p{L}\p{N}]+/gu, " ")
    .replace(/\s+/g, " ")
    .trim();
}

const SCHOOL_INDEX = SCHOOLS.map((school, index) => {
  const nameNorm = normalizeSchool(school.name);
  return {
    school,
    index,
    nameNorm,
    words: new Set(nameNorm.split(" ").filter(Boolean)),
    haystack: normalizeSchool(
      `${school.name} ${school.ministryNumber} ${school.zone} ${school.district}`,
    ),
  };
});

/** A query token matches as a substring, or without a trailing «ه» so
 *  «عشره» still finds «عشر» (and vice versa via substring). */
function schoolTokenMatches(token: string, haystack: string): boolean {
  if (haystack.includes(token)) return true;
  return token.length > 3 && token.endsWith("ه")
    ? haystack.includes(token.slice(0, -1))
    : false;
}

function searchSchools(query: string): SchoolOption[] {
  const tokens = normalizeSchool(query).split(/\s+/).filter(Boolean);
  if (tokens.length === 0) return [];
  const phrase = tokens.join(" ");
  const scored: { school: SchoolOption; rank: number[] }[] = [];
  for (const entry of SCHOOL_INDEX) {
    if (!tokens.every((token) => schoolTokenMatches(token, entry.haystack)))
      continue;
    const phraseRank =
      entry.nameNorm === phrase
        ? 0
        : entry.nameNorm.startsWith(phrase)
          ? 1
          : entry.nameNorm.includes(phrase)
            ? 2
            : 3;
    const exactWords = tokens.filter(
      (token) =>
        entry.words.has(token) ||
        (token.length > 3 &&
          token.endsWith("ه") &&
          entry.words.has(token.slice(0, -1))),
    ).length;
    scored.push({
      school: entry.school,
      rank: [phraseRank, -exactWords, entry.nameNorm.length, entry.index],
    });
  }
  scored.sort((a, b) => {
    for (let i = 0; i < a.rank.length; i += 1) {
      const diff = (a.rank[i] ?? 0) - (b.rank[i] ?? 0);
      if (diff !== 0) return diff;
    }
    return 0;
  });
  return scored.map(({ school }) => school);
}

const SCHOOL_SUGGESTIONS_SHOWN = 60;

const numberFmt = new Intl.NumberFormat("en-US", {
  maximumFractionDigits: 2,
});
function fmt(value: number | null | undefined): string {
  if (value === null || value === undefined || Number.isNaN(value)) return "—";
  return numberFmt.format(value);
}

function unitLabel(unit: string | null): string {
  if (!unit) return "—";
  return unit === "²م" ? "م²" : unit;
}

/** Strict quantity parsing. Decimals («12.5», «12,5», «٧٫٢٥») and
 *  thousands separators («1,000» = 1000, «1,000.5») are accepted;
 *  anything else («12abc», «1.2.3», «1e2», empty) is NaN so callers
 *  reject it instead of silently reading a prefix. A comma followed
 *  by exactly three digits in valid grouping is a thousands separator;
 *  a comma with any other digit count is a decimal comma. */
function parseQty(text: string): number {
  const cleaned = text
    .replace(/[٠-٩]/g, (d) => String("٠١٢٣٤٥٦٧٨٩".indexOf(d)))
    .replace(/٫/g, ".")
    .replace(/٬/g, ",")
    .trim();
  let normalized: string | null = null;
  if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(cleaned)) {
    normalized = cleaned.replace(/,/g, ""); // thousands separators
  } else if (/^-?\d+([.,]\d+)?$/.test(cleaned)) {
    normalized = cleaned.replace(",", "."); // plain or decimal comma
  }
  if (normalized === null) return NaN;
  const value = Number(normalized);
  return Number.isFinite(value) ? value : NaN;
}

interface DecodedImage {
  source: CanvasImageSource;
  width: number;
  height: number;
  cleanup: () => void;
}

/** Decode an image blob, honouring EXIF orientation. createImageBitmap
 *  is tried first (with and without the orientation option, which older
 *  browsers reject), then a plain <img> over an object URL — some
 *  formats/browsers only decode through one of the two paths. */
async function decodeImage(blob: Blob): Promise<DecodedImage> {
  if (typeof createImageBitmap === "function") {
    for (const options of [
      { imageOrientation: "from-image" } as ImageBitmapOptions,
      undefined,
    ]) {
      try {
        const bitmap = await createImageBitmap(blob, options);
        return {
          source: bitmap,
          width: bitmap.width,
          height: bitmap.height,
          cleanup: () => bitmap.close(),
        };
      } catch {
        // fall through to the next decoder
      }
    }
  }
  const objectUrl = URL.createObjectURL(blob);
  try {
    const image = await loadImageElement(objectUrl);
    return {
      source: image,
      width: image.naturalWidth,
      height: image.naturalHeight,
      cleanup: () => URL.revokeObjectURL(objectUrl),
    };
  } catch (error) {
    URL.revokeObjectURL(objectUrl);
    throw error;
  }
}

function loadImageElement(
  src: string,
  crossOrigin?: "anonymous",
): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const image = new Image();
    if (crossOrigin) image.crossOrigin = crossOrigin;
    image.onload = () => resolve(image);
    image.onerror = () => reject(new Error("تعذّرت قراءة الصورة"));
    image.src = src;
  });
}

/** Draw a decoded image onto a white-backed canvas capped at maxDim and
 *  return it as JPEG base64 with its pixel size (aspect preserved). */
function canvasJpeg(
  decoded: DecodedImage,
  maxDim: number,
  quality: number,
): ExcelPhoto & { dataUrl: string } {
  const scale = Math.min(
    1,
    maxDim / Math.max(1, decoded.width, decoded.height),
  );
  const canvas = document.createElement("canvas");
  canvas.width = Math.max(1, Math.round(decoded.width * scale));
  canvas.height = Math.max(1, Math.round(decoded.height * scale));
  const context = canvas.getContext("2d");
  if (!context) throw new Error("تعذّرت معالجة الصورة");
  // JPEG has no transparency: flatten onto white instead of black.
  context.fillStyle = "#ffffff";
  context.fillRect(0, 0, canvas.width, canvas.height);
  context.drawImage(decoded.source, 0, 0, canvas.width, canvas.height);
  const dataUrl = canvas.toDataURL("image/jpeg", quality);
  const dataBase64 = dataUrl.split(",")[1] ?? "";
  if (!dataBase64) throw new Error("تعذّرت معالجة الصورة");
  return { dataBase64, dataUrl, width: canvas.width, height: canvas.height };
}

/** Downscale a picked photo to max 1600px JPEG so uploads stay light,
 *  and in the same pass make the max-720px JPEG the Excel export embeds,
 *  so export never needs to read the photo back from a URL. */
async function preparePhoto(file: File): Promise<{
  dataBase64: string;
  previewUrl: string;
  thumb: ExcelPhoto;
}> {
  const decoded = await decodeImage(file);
  try {
    const full = canvasJpeg(decoded, 1600, 0.85);
    const thumb = canvasJpeg(decoded, 720, 0.82);
    return {
      dataBase64: full.dataBase64,
      previewUrl: full.dataUrl,
      thumb: {
        dataBase64: thumb.dataBase64,
        width: thumb.width,
        height: thumb.height,
      },
    };
  } finally {
    decoded.cleanup();
  }
}

/** JPEG for the Excel export, with pixel size for aspect-preserving
 *  placement; null only when every read path fails (the caller warns
 *  the user instead of dropping the photo silently).
 *
 *  Read order matters: a photo attached in this session already carries
 *  its export JPEG (thumb/pending bytes), so it is used directly with
 *  no network read at all — fetching the data: preview URL is exactly
 *  what the sandboxed frame blocked («تعذّرت قراءة 2 صورة»). Only a
 *  photo loaded from a saved form is fetched from its blob URL, with
 *  an <img> decode as fallback. */
async function photoThumbnail(photo: PhotoState): Promise<ExcelPhoto | null> {
  if (photo.thumb) return photo.thumb;
  if (photo.pending) {
    try {
      const image = await loadImageElement(
        `data:image/jpeg;base64,${photo.pending.dataBase64}`,
      );
      const thumb = canvasJpeg(
        {
          source: image,
          width: image.naturalWidth,
          height: image.naturalHeight,
          cleanup: () => undefined,
        },
        720,
        0.82,
      );
      return {
        dataBase64: thumb.dataBase64,
        width: thumb.width,
        height: thumb.height,
      };
    } catch {
      return null;
    }
  }
  const attempts: (() => Promise<DecodedImage>)[] = [
    async () => {
      const response = await fetch(photo.url, {
        credentials: "same-origin",
      });
      if (!response.ok) throw new Error("تعذّرت قراءة الصورة");
      return decodeImage(await response.blob());
    },
    async () => {
      const image = await loadImageElement(photo.url, "anonymous");
      return {
        source: image,
        width: image.naturalWidth,
        height: image.naturalHeight,
        cleanup: () => undefined,
      };
    },
  ];
  for (const attempt of attempts) {
    let decoded: DecodedImage | null = null;
    try {
      decoded = await attempt();
      const thumb = canvasJpeg(decoded, 720, 0.82);
      return {
        dataBase64: thumb.dataBase64,
        width: thumb.width,
        height: thumb.height,
      };
    } catch {
      // try the next read path
    } finally {
      decoded?.cleanup();
    }
  }
  return null;
}

function SourceBadge({ source }: { source: CatalogSource }) {
  return (
    <span
      className={`inline-flex shrink-0 items-center rounded-full px-2 py-0.5 text-xs font-semibold ${
        source === "contract"
          ? "bg-[var(--accent)] text-[var(--on-accent)]"
          : "bg-[var(--sage-soft)] text-[var(--sage)]"
      }`}
    >
      {source === "contract" ? "تعاقدي" : "إضافي IFM"}
    </span>
  );
}

const FILTERS: { value: string; label: string }[] = [
  { value: "all", label: "كل البنود" },
  { value: "contract", label: "التعاقدية (49)" },
  { value: "additional", label: "الإضافية IFM (35)" },
  { value: "الاعمال المدنيه", label: "مدنية" },
  { value: "اعمال كهرباء", label: "كهرباء" },
  { value: "اعمال ميكانيكا", label: "ميكانيكا" },
];

export function App() {
  const queryClient = useQueryClient();
  const formsQuery = useQuery({
    queryKey: ["forms"],
    queryFn: () => api.listForms({}),
  });

  const [formId, setFormId] = useState<number | null>(null);
  const [schoolName, setSchoolName] = useState("");
  const [ministryNumber, setMinistryNumber] = useState("");
  const [zone, setZone] = useState("");
  const [district, setDistrict] = useState("");
  const [rows, setRows] = useState<RowState[]>([]);
  const [dirty, setDirty] = useState(false);
  const [savedAt, setSavedAt] = useState<string | null>(null);
  const [schoolError, setSchoolError] = useState("");
  const [schoolSuggestionsOpen, setSchoolSuggestionsOpen] = useState(false);
  const [activeSchoolIndex, setActiveSchoolIndex] = useState(0);
  const [schoolFillNote, setSchoolFillNote] = useState("");
  const [query, setQuery] = useState("");
  const [filter, setFilter] = useState("all");
  const [showSaved, setShowSaved] = useState(false);
  const [printMode, setPrintMode] = useState(false);
  const [expanded, setExpanded] = useState<Set<string>>(new Set());
  const [toast, setToast] = useState<{ kind: "ok" | "err"; text: string } | null>(
    null,
  );
  const [confirm, setConfirm] = useState<{
    title: string;
    body: string;
    actionLabel: string;
    onConfirm: () => void;
  } | null>(null);
  const [lightbox, setLightbox] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [addQty, setAddQty] = useState<Record<string, string>>({});
  const [lastAdded, setLastAdded] = useState<string | null>(null);
  // clientKey of the row whose item is being replaced from search results;
  // the row keeps its position, quantity and photos.
  const [replacingKey, setReplacingKey] = useState<string | null>(null);
  const toastTimer = useRef<number | undefined>(undefined);

  function showToast(kind: "ok" | "err", text: string) {
    setToast({ kind, text });
    window.clearTimeout(toastTimer.current);
    toastTimer.current = window.setTimeout(() => setToast(null), 4500);
  }

  const results = useMemo(
    () =>
      query.trim() || filter !== "all" ? searchCatalog(query, filter) : [],
    [query, filter],
  );
  const schoolSuggestions = useMemo(
    () => (schoolName.trim() ? searchSchools(schoolName) : []),
    [schoolName],
  );
  const shownSchoolSuggestions = schoolSuggestions.slice(
    0,
    SCHOOL_SUGGESTIONS_SHOWN,
  );

  useEffect(() => {
    if (!schoolSuggestionsOpen) return;
    document
      .getElementById(`school-option-${activeSchoolIndex}`)
      ?.scrollIntoView({ block: "nearest" });
  }, [activeSchoolIndex, schoolSuggestionsOpen]);

  function pickSchool(school: SchoolOption) {
    setSchoolName(school.name);
    setMinistryNumber(school.ministryNumber);
    setZone(school.zone);
    setDistrict(school.district);
    setSchoolError("");
    setSchoolSuggestionsOpen(false);
    setSchoolFillNote(
      school.district
        ? `تعبّت بيانات «${school.name}» تلقائيًا: الرقم الوزاري والزون والحي، وتقدر تعدّل أي خانة يدويًا`
        : `تعبّى الرقم الوزاري والزون لـ«${school.name}»، والحي غير موجود في الدليل فاكتبه يدويًا`,
    );
    touch();
  }

  const addedCounts = useMemo(() => {
    const counts = new Map<string, number>();
    for (const row of rows)
      counts.set(row.catalogId, (counts.get(row.catalogId) ?? 0) + 1);
    return counts;
  }, [rows]);

  const total = rows.reduce((sum, row) => {
    const qty = parseQty(row.quantity);
    return sum + (row.unitPrice ?? 0) * (Number.isNaN(qty) ? 0 : qty);
  }, 0);
  const pricedRows = rows.filter((row) => !row.heading).length;

  function touch() {
    setDirty(true);
  }

  function addItem(item: CatalogItem) {
    if (replacingKey !== null) {
      replaceRowItem(replacingKey, item);
      return;
    }
    if (rows.length >= MAX_ITEMS) {
      showToast("err", `الحد الأقصى ${MAX_ITEMS} بندًا في النموذج الواحد`);
      return;
    }
    const qtyText = addQty[item.id] ?? "1";
    const qty = item.heading ? 1 : parseQty(qtyText);
    if (!(qty > 0)) {
      showToast("err", "اكتب كمية صحيحة أكبر من صفر قبل الإضافة");
      document.getElementById(`add-qty-${item.id}`)?.focus();
      return;
    }
    setRows((prev) => [
      ...prev,
      {
        clientKey: nextKey("row"),
        itemId: null,
        catalogId: item.id,
        source: item.source,
        itemNumber: item.number,
        category: item.category,
        description: item.description,
        unit: item.unit,
        unitPrice: item.unitPrice,
        heading: item.heading === true,
        quantity: String(qty),
        photos: [],
      },
    ]);
    touch();
    // The add-quantity resets to 1 so re-adding the same item never
    // silently reuses the previous quantity.
    setAddQty((prev) => {
      const next = { ...prev };
      delete next[item.id];
      return next;
    });
    // Search text and results stay exactly as they are so the next item
    // can be picked straight away; feedback is a small line in the panel.
    setLastAdded(
      item.heading
        ? `أُضيف العنوان «${item.description.slice(0, 45)}»`
        : `أُضيف بند ${item.number ?? ""} بكمية ${fmt(qty)} ${unitLabel(item.unit)}`,
    );
  }

  /** Swap the catalog item inside an existing row: position, quantity,
   *  photos and the saved row id all stay; category/unit/price/source
   *  update to the new item. */
  function replaceRowItem(clientKey: string, item: CatalogItem) {
    const index = rows.findIndex((r) => r.clientKey === clientKey);
    if (index === -1) {
      setReplacingKey(null);
      return;
    }
    setRows((prev) =>
      prev.map((r) =>
        r.clientKey === clientKey
          ? {
              ...r,
              catalogId: item.id,
              source: item.source,
              itemNumber: item.number,
              category: item.category,
              description: item.description,
              unit: item.unit,
              unitPrice: item.unitPrice,
              heading: item.heading === true,
            }
          : r,
      ),
    );
    touch();
    setReplacingKey(null);
    setLastAdded(
      `استُبدل بند الصف ${index + 1} بـ${item.heading ? "العنوان" : `بند ${item.number ?? ""}`} وبقيت الكمية والصور كما هي`,
    );
    showToast("ok", `استُبدل بند الصف ${index + 1} وبقيت كميته وصوره`);
  }

  function startReplace(row: RowState) {
    setReplacingKey(row.clientKey);
    setLastAdded(null);
    document
      .getElementById("item-search")
      ?.scrollIntoView({ behavior: "smooth", block: "start" });
    document.getElementById("item-search")?.focus({ preventScroll: true });
  }

  function removeRow(row: RowState) {
    const doRemove = () => {
      setRows((prev) => prev.filter((r) => r.clientKey !== row.clientKey));
      touch();
    };
    if (row.photos.length > 0) {
      setConfirm({
        title: "حذف البند؟",
        body: `هذا البند مرتبط بـ ${row.photos.length} صورة، وستُحذف الصور معه عند الحفظ.`,
        actionLabel: "حذف البند",
        onConfirm: doRemove,
      });
    } else {
      doRemove();
    }
  }

  function moveRow(index: number, direction: -1 | 1) {
    setRows((prev) => {
      const next = [...prev];
      const target = index + direction;
      if (target < 0 || target >= next.length) return prev;
      const current = next[index];
      const other = next[target];
      if (!current || !other) return prev;
      next[index] = other;
      next[target] = current;
      return next;
    });
    touch();
  }

  async function attachPhotos(row: RowState, files: FileList | null) {
    if (!files || files.length === 0) return;
    const remaining = MAX_PHOTOS_PER_ITEM - row.photos.length;
    if (remaining <= 0) {
      showToast(
        "err",
        `الحد الأقصى ${MAX_PHOTOS_PER_ITEM} صور لكل بند، وهذا البند عنده ${MAX_PHOTOS_PER_ITEM} صور. احذف صورة أولًا إذا تبي تستبدلها.`,
      );
      return;
    }
    const selected = Array.from(files);
    // Only as many as fit under the cap are read; the rest are refused
    // with a clear count, never silently dropped or over-attached.
    const accepted = selected.slice(0, remaining);
    const overLimit = selected.length - accepted.length;
    setBusy(true);
    try {
      const prepared: PhotoState[] = [];
      let notImages = 0;
      let unreadable = 0;
      for (const file of accepted) {
        const looksLikeImage =
          file.type.startsWith("image/") ||
          /\.(jpe?g|png|webp|gif|bmp|avif|heic|heif)$/i.test(file.name);
        if (!looksLikeImage) {
          notImages += 1;
          continue;
        }
        try {
          const { dataBase64, previewUrl, thumb } = await preparePhoto(file);
          prepared.push({
            key: nextKey("photo"),
            id: null,
            url: previewUrl,
            pending: {
              dataBase64,
              mimeType: "image/jpeg",
              fileName: file.name,
            },
            thumb,
          });
        } catch {
          // One unreadable file (e.g. HEIC this browser cannot decode)
          // must not block the rest of the selection.
          unreadable += 1;
        }
      }
      if (prepared.length > 0) {
        setRows((prev) =>
          prev.map((r) =>
            r.clientKey === row.clientKey
              ? {
                  ...r,
                  photos: [...r.photos, ...prepared].slice(
                    0,
                    MAX_PHOTOS_PER_ITEM,
                  ),
                }
              : r,
          ),
        );
        touch();
      }
      const notes: string[] = [];
      if (overLimit > 0)
        notes.push(
          `رُفضت ${overLimit} صورة لأن الحد الأقصى ${MAX_PHOTOS_PER_ITEM} صور لكل بند`,
        );
      if (unreadable > 0)
        notes.push(
          `تعذّرت قراءة ${unreadable} صورة (جرّب JPG أو PNG بدل صيغ مثل HEIC)`,
        );
      if (notImages > 0) notes.push(`${notImages} ملف ليس صورة`);
      if (prepared.length === 0) {
        showToast(
          "err",
          notes.length > 0
            ? `ما أُرفقت أي صورة: ${notes.join("، ")}`
            : "الملفات المختارة ليست صورًا",
        );
      } else if (notes.length > 0) {
        showToast(
          "err",
          `أُرفقت ${prepared.length} صورة، و${notes.join("، ")}`,
        );
      } else {
        showToast(
          "ok",
          `أُرفقت الصور (${row.photos.length + prepared.length}/${MAX_PHOTOS_PER_ITEM})، وتُحفظ نهائيًا مع حفظ النموذج`,
        );
      }
    } finally {
      setBusy(false);
    }
  }

  const deletePhotoMutation = useMutation({
    mutationFn: (photoId: number) => api.deletePhoto({ photoId }),
    onError: () => showToast("err", "تعذّر حذف الصورة"),
  });

  function removePhoto(row: RowState, photo: PhotoState) {
    const doRemove = () => {
      setRows((prev) =>
        prev.map((r) =>
          r.clientKey === row.clientKey
            ? { ...r, photos: r.photos.filter((p) => p.key !== photo.key) }
            : r,
        ),
      );
      touch();
      if (photo.id !== null) deletePhotoMutation.mutate(photo.id);
    };
    // A saved photo is deleted from the server immediately and cannot
    // be recovered by closing without saving — confirm first. A photo
    // not saved yet only leaves the form, so it goes without asking.
    if (photo.id !== null) {
      setConfirm({
        title: "حذف الصورة؟",
        body: "هذه الصورة محفوظة، وحذفها نهائي من الخادم ولا يمكن التراجع عنه حتى لو أغلقت الصفحة دون حفظ.",
        actionLabel: "حذف الصورة نهائيًا",
        onConfirm: doRemove,
      });
    } else {
      doRemove();
    }
  }

  async function save() {
    if (!schoolName.trim()) {
      setSchoolError("اكتب اسم المدرسة قبل الحفظ");
      document.getElementById("school-name")?.focus();
      return;
    }
    setSchoolError("");
    const invalid = rows.find(
      (row) => !row.heading && !(parseQty(row.quantity) > 0),
    );
    if (invalid) {
      showToast("err", "فيه بند كميته غير صحيحة، صحّح الكمية ثم احفظ");
      return;
    }
    setBusy(true);
    try {
      const saved = await api.saveForm({
        id: formId,
        schoolName: schoolName.trim(),
        ministryNumber: ministryNumber.trim(),
        zone: zone.trim(),
        district: district.trim(),
        items: rows.map((row) => ({
          clientKey: row.clientKey,
          id: row.itemId,
          catalogId: row.catalogId,
          source: row.source,
          itemNumber: row.itemNumber,
          category: row.category,
          description: row.description,
          unit: row.unit,
          unitPrice: row.unitPrice,
          quantity: row.heading ? 1 : parseQty(row.quantity),
        })),
      });
      const idByKey = new Map(saved.rows.map((r) => [r.clientKey, r.itemId]));
      let nextRows = rows.map((row) => ({
        ...row,
        itemId: idByKey.get(row.clientKey) ?? row.itemId,
      }));

      // Upload pending photos now that every row has a server id.
      let photoFailures = 0;
      for (const row of nextRows) {
        if (row.itemId === null) continue;
        const uploaded: PhotoState[] = [];
        for (const photo of row.photos) {
          if (!photo.pending) {
            uploaded.push(photo);
            continue;
          }
          try {
            const result = await api.addPhoto({
              itemId: row.itemId,
              dataBase64: photo.pending.dataBase64,
              mimeType: photo.pending.mimeType,
              fileName: photo.pending.fileName,
            });
            uploaded.push({
              key: photo.key,
              id: result.photo.id,
              url: result.photo.url,
              // Keep the export JPEG for this session so exporting right
              // after saving still needs no photo fetch.
              thumb: photo.thumb,
            });
          } catch {
            photoFailures += 1;
            uploaded.push(photo);
          }
        }
        nextRows = nextRows.map((r) =>
          r.clientKey === row.clientKey ? { ...r, photos: uploaded } : r,
        );
      }

      setFormId(saved.id);
      setRows(nextRows);
      setSavedAt(new Date().toISOString());
      await queryClient.invalidateQueries({ queryKey: ["forms"] });
      if (photoFailures > 0) {
        setDirty(true);
        showToast(
          "err",
          `حُفظ النموذج لكن تعذّر رفع ${photoFailures} صورة، اضغط حفظ مرة ثانية`,
        );
      } else {
        setDirty(false);
        showToast("ok", "حُفظ النموذج بنجاح");
      }
    } catch (error) {
      showToast(
        "err",
        error instanceof Error ? error.message : "تعذّر حفظ النموذج",
      );
    } finally {
      setBusy(false);
    }
  }

  function resetForm() {
    setFormId(null);
    setSchoolName("");
    setMinistryNumber("");
    setZone("");
    setDistrict("");
    setRows([]);
    setDirty(false);
    setSavedAt(null);
    setSchoolError("");
    setSchoolSuggestionsOpen(false);
    setSchoolFillNote("");
    setQuery("");
    setFilter("all");
    setReplacingKey(null);
  }

  function newForm() {
    if (dirty) {
      setConfirm({
        title: "نموذج جديد؟",
        body: "عندك تعديلات غير محفوظة في النموذج الحالي، وستضيع إذا بدأت نموذجًا جديدًا.",
        actionLabel: "ابدأ جديدًا",
        onConfirm: resetForm,
      });
    } else {
      resetForm();
    }
  }

  async function openForm(id: number) {
    setBusy(true);
    try {
      const { form } = await api.getForm({ id });
      if (!form) {
        showToast("err", "النموذج غير موجود، ربما حُذف");
        return;
      }
      setFormId(form.id);
      setSchoolName(form.schoolName);
      setMinistryNumber(form.ministryNumber);
      setZone(form.zone);
      setDistrict(form.district);
      setRows(
        form.items.map((item) => ({
          clientKey: nextKey("row"),
          itemId: item.id,
          catalogId: item.catalogId,
          source: item.source,
          itemNumber: item.itemNumber,
          category: item.category,
          description: item.description,
          unit: item.unit,
          unitPrice: item.unitPrice,
          heading: item.unitPrice === null && item.unit === null,
          quantity: String(item.quantity),
          photos: item.photos.map((photo) => ({
            key: nextKey("photo"),
            id: photo.id,
            url: photo.url,
          })),
        })),
      );
      setSavedAt(form.updatedAt);
      setSchoolSuggestionsOpen(false);
      setSchoolFillNote("");
      setDirty(false);
      setShowSaved(false);
      setReplacingKey(null);
      showToast("ok", "فُتح النموذج المحفوظ");
    } catch {
      showToast("err", "تعذّر فتح النموذج");
    } finally {
      setBusy(false);
    }
  }

  const deleteFormMutation = useMutation({
    mutationFn: (id: number) => api.deleteForm({ id }),
    onSuccess: async (_data, id) => {
      await queryClient.invalidateQueries({ queryKey: ["forms"] });
      if (id === formId) resetForm();
      showToast("ok", "حُذف النموذج");
    },
    onError: () => showToast("err", "تعذّر حذف النموذج"),
  });

  const [exporting, setExporting] = useState(false);

  async function exportExcel() {
    if (rows.length === 0 || exporting) return;
    // Same quantity check as saving: zero/negative/blank/invalid never
    // leaves in an exported file silently.
    const invalidIndex = rows.findIndex(
      (row) => !row.heading && !(parseQty(row.quantity) > 0),
    );
    if (invalidIndex !== -1) {
      showToast(
        "err",
        `كمية البند ${invalidIndex + 1} غير صحيحة (صفر أو فارغة أو غير رقمية)، صحّحها ثم صدّر`,
      );
      document
        .getElementById(`qty-${rows[invalidIndex]?.clientKey}`)
        ?.focus();
      return;
    }
    setExporting(true);
    try {
      let photoFailures = 0;
      let photoOverflow = 0;
      const excelRows = await Promise.all(
        rows.map(async (row) => {
          // At most 5 photos per item go into «صور الأعمال». A legacy
          // form saved before the cap can hold more; the extras are
          // reported below, never dropped silently.
          const capped = row.photos.slice(0, MAX_PHOTOS_PER_ITEM);
          photoOverflow += row.photos.length - capped.length;
          const thumbs = await Promise.all(
            capped.map((photo) => photoThumbnail(photo)),
          );
          const okThumbs = thumbs.filter(
            (thumb): thumb is ExcelPhoto => thumb !== null,
          );
          photoFailures += thumbs.length - okThumbs.length;
          const qty = parseQty(row.quantity);
          return {
            catalogId: row.catalogId,
            source: row.source,
            itemNumber: row.itemNumber,
            description: row.description,
            category: row.category,
            sourceLabel: row.source === "contract" ? "تعاقدي" : "إضافي IFM",
            // Unit exported verbatim as stored in the sheet («²م»).
            unit: row.unit,
            quantity: row.heading ? null : qty,
            unitPrice: row.unitPrice,
            heading: row.heading,
            // The count written in the sheet is the photos actually
            // embedded in the file.
            photoCount: okThumbs.length,
            photos: okThumbs,
          };
        }),
      );
      const download = () => {
        const bytes = buildXlsx({
          schoolName: schoolName.trim(),
          ministryNumber: ministryNumber.trim(),
          zone: zone.trim(),
          district: district.trim(),
          exportedAt: new Date(),
          rows: excelRows,
        });
        const blob = new Blob([bytes.buffer as ArrayBuffer], {
          type: XLSX_MIME,
        });
        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");
        const safeName =
          schoolName.trim().replace(/[\\/:*?"<>|]/g, "").trim() || "المدرسة";
        link.href = url;
        link.download = `بنود إصلاحات مدرسة ${safeName}.xlsx`;
        link.click();
        URL.revokeObjectURL(url);
        showToast("ok", "نُزّل ملف النموذج المعتمد معبّأً ببيانات المدرسة والبنود");
      };
      if (photoFailures > 0 || photoOverflow > 0) {
        // A corrupted/unreadable or over-cap photo is never dropped
        // silently.
        const parts: string[] = [];
        if (photoFailures > 0)
          parts.push(
            `تعذّرت قراءة ${photoFailures} صورة مرفقة، ولن تظهر في ملف Excel`,
          );
        if (photoOverflow > 0)
          parts.push(
            `${photoOverflow} صورة فوق حد ${MAX_PHOTOS_PER_ITEM} صور لكل بند، ولن تظهر في الملف`,
          );
        setConfirm({
          title: "صور لن تظهر في الملف",
          body: `${parts.join("، و")}. تصدّر الملف بدونها؟`,
          actionLabel: "تصدير بدونها",
          onConfirm: download,
        });
      } else {
        download();
      }
    } catch {
      showToast("err", "تعذّر إنشاء ملف Excel، حاول مرة ثانية");
    } finally {
      setExporting(false);
    }
  }

  const savedForms: SavedForm[] = formsQuery.data?.forms ?? [];

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        setLightbox(null);
        setConfirm(null);
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);

  if (printMode) {
    return (
      <PrintSheet
        schoolName={schoolName}
        ministryNumber={ministryNumber}
        zone={zone}
        district={district}
        rows={rows}
        total={total}
        onBack={() => setPrintMode(false)}
        onPhoto={setLightbox}
        lightbox={lightbox}
        onCloseLightbox={() => setLightbox(null)}
      />
    );
  }

  return (
    <div dir="rtl" className="min-h-screen bg-[var(--bg)] text-[var(--text)]">
      <SafeAreaTopScrim backgroundColor="var(--bg)" />
      <main className="mx-auto w-full max-w-6xl px-4 pb-32">
        {/* Toolbar */}
        <div className="flex flex-wrap items-center gap-2 pt-4">
          <button
            type="button"
            onClick={() => setShowSaved((v) => !v)}
            aria-expanded={showSaved}
            className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] px-4 py-2 text-sm font-semibold"
          >
            النماذج المحفوظة
            <span className="num mr-2 rounded-full bg-[var(--sage-soft)] px-2 py-0.5 text-xs text-[var(--sage)]">
              {savedForms.length}
            </span>
          </button>
          <button
            type="button"
            onClick={newForm}
            className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] px-4 py-2 text-sm font-semibold"
          >
            نموذج جديد
          </button>
          <div className="ms-auto flex flex-wrap gap-2">
            <button
              type="button"
              onClick={() => void exportExcel()}
              disabled={rows.length === 0 || exporting}
              className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] px-4 py-2 text-sm font-semibold disabled:opacity-40"
            >
              {exporting ? "جارٍ إنشاء الملف…" : "تصدير Excel"}
            </button>
            <button
              type="button"
              onClick={() => setPrintMode(true)}
              disabled={rows.length === 0}
              className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] px-4 py-2 text-sm font-semibold disabled:opacity-40"
            >
              عرض الطباعة
            </button>
          </div>
        </div>

        <p className="mt-2 text-sm text-[var(--dim)]" role="status">
          {dirty
            ? "عندك تعديلات غير محفوظة"
            : savedAt
              ? `آخر حفظ: ${new Date(savedAt).toLocaleString("ar-SA-u-nu-latn")}`
              : "نموذج جديد لم يُحفظ بعد"}
        </p>

        {/* Saved forms panel */}
        {showSaved && (
          <section
            aria-label="النماذج المحفوظة"
            className="mt-3 rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-3"
          >
            {formsQuery.isPending ? (
              <p className="py-4 text-center text-sm text-[var(--dim)]">
                جارٍ تحميل النماذج…
              </p>
            ) : savedForms.length === 0 ? (
              <p className="py-4 text-center text-sm text-[var(--dim)]">
                ما فيه نماذج محفوظة بعد. عبّئ النموذج واضغط «حفظ النموذج».
              </p>
            ) : (
              <ul className="divide-y divide-[var(--border)]">
                {savedForms.map((form) => (
                  <li
                    key={form.id}
                    className="flex flex-wrap items-center gap-2 py-3"
                  >
                    <div className="min-w-0 flex-1">
                      <p className="truncate font-semibold">
                        {form.schoolName || "بدون اسم"}
                        {form.id === formId && (
                          <span className="mr-2 rounded-full bg-[var(--sage-soft)] px-2 py-0.5 text-xs font-semibold text-[var(--sage)]">
                            المفتوح الآن
                          </span>
                        )}
                      </p>
                      <p className="text-sm text-[var(--dim)]">
                        {[
                          form.ministryNumber && `الرقم الوزاري ${form.ministryNumber}`,
                          form.zone && `زون ${form.zone}`,
                          form.district && `حي ${form.district}`,
                          `${form.itemCount} بند`,
                          `الإجمالي ${fmt(form.total)}`,
                        ]
                          .filter(Boolean)
                          .join(" · ")}
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => void openForm(form.id)}
                      disabled={busy}
                      className="rounded-[var(--radius)] bg-[var(--accent)] px-4 py-2 text-sm font-semibold text-[var(--on-accent)] disabled:opacity-40"
                    >
                      فتح
                    </button>
                    <button
                      type="button"
                      aria-label={`حذف نموذج ${form.schoolName}`}
                      onClick={() =>
                        setConfirm({
                          title: "حذف النموذج؟",
                          body: `سيُحذف نموذج «${form.schoolName || "بدون اسم"}» ببنوده وصوره نهائيًا.`,
                          actionLabel: "حذف نهائي",
                          onConfirm: () => deleteFormMutation.mutate(form.id),
                        })
                      }
                      className="rounded-[var(--radius)] border border-[var(--border)] px-3 py-2 text-sm font-semibold text-[var(--danger)]"
                    >
                      حذف
                    </button>
                  </li>
                ))}
              </ul>
            )}
          </section>
        )}

        {/* School data */}
        <section aria-label="بيانات المدرسة" className="mt-4">
          <h2 className="text-lg font-bold">بيانات المدرسة</h2>
          <div className="mt-2 grid grid-cols-2 gap-2.5 rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-3 lg:grid-cols-5">
            <div className="relative col-span-2">
              <label htmlFor="school-name" className="mb-1 block text-sm font-semibold">
                اسم المدرسة
              </label>
              <input
                {...FIELDS.saveForm.schoolName}
                id="school-name"
                value={schoolName}
                autoComplete="off"
                role="combobox"
                aria-expanded={schoolSuggestionsOpen}
                aria-controls="school-suggestions"
                aria-autocomplete="list"
                aria-activedescendant={
                  schoolSuggestionsOpen && shownSchoolSuggestions.length > 0
                    ? `school-option-${activeSchoolIndex}`
                    : undefined
                }
                onChange={(e) => {
                  setSchoolName(e.target.value);
                  setSchoolError("");
                  setSchoolFillNote("");
                  setActiveSchoolIndex(0);
                  setSchoolSuggestionsOpen(e.target.value.trim().length > 0);
                  touch();
                }}
                onFocus={() => {
                  if (schoolName.trim()) setSchoolSuggestionsOpen(true);
                }}
                onBlur={() => {
                  window.setTimeout(() => setSchoolSuggestionsOpen(false), 200);
                }}
                onKeyDown={(e) => {
                  if (e.key === "ArrowDown" || e.key === "ArrowUp") {
                    e.preventDefault();
                    if (!schoolSuggestionsOpen && schoolName.trim()) {
                      setSchoolSuggestionsOpen(true);
                      return;
                    }
                    const delta = e.key === "ArrowDown" ? 1 : -1;
                    setActiveSchoolIndex((prev) =>
                      Math.min(
                        Math.max(prev + delta, 0),
                        Math.max(shownSchoolSuggestions.length - 1, 0),
                      ),
                    );
                  } else if (e.key === "Enter" && schoolSuggestionsOpen) {
                    const school = shownSchoolSuggestions[activeSchoolIndex];
                    if (school) {
                      e.preventDefault();
                      pickSchool(school);
                    }
                  } else if (e.key === "Escape") {
                    setSchoolSuggestionsOpen(false);
                  }
                }}
                placeholder="اكتب اسم المدرسة وبتطلع المقترحات… مثال: الثانويه التاسعه عشر"
                className="w-full rounded-[var(--radius)] border border-[var(--border)] bg-[var(--bg)] px-3 py-2"
              />
              {schoolSuggestionsOpen && schoolName.trim() && (
                <div
                  id="school-suggestions"
                  role="listbox"
                  aria-label="مقترحات المدارس"
                  className="absolute inset-x-0 top-full z-30 mt-1 max-h-[45dvh] overflow-y-auto overscroll-contain rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] shadow-lg"
                >
                  {schoolSuggestions.length === 0 ? (
                    <p className="px-3 py-3 text-sm text-[var(--dim)]">
                      ما لقينا مدرسة بهذا الاسم في القائمة، تقدر تكمّل كتابة
                      الاسم يدويًا وتعبّي الرقم الوزاري والزون والحي بنفسك.
                    </p>
                  ) : (
                    <>
                      <p
                        className="sticky top-0 border-b border-[var(--border)] bg-[var(--surface-alt)] px-3 py-2 text-xs font-semibold text-[var(--dim)]"
                        role="status"
                      >
                        {schoolSuggestions.length} مدرسة مطابقة
                        {schoolSuggestions.length >
                          shownSchoolSuggestions.length &&
                          ` — المعروض أول ${shownSchoolSuggestions.length}، اكتب كلمة إضافية لتضييق النتائج`}
                        {" · اضغط على المدرسة وبتتعبّى بياناتها تلقائيًا"}
                      </p>
                      <ul className="divide-y divide-[var(--border)]">
                        {shownSchoolSuggestions.map((school, index) => (
                          <li key={`${school.ministryNumber}-${school.name}`}>
                            <button
                              type="button"
                              id={`school-option-${index}`}
                              role="option"
                              aria-selected={index === activeSchoolIndex}
                              aria-label={`اختيار ${school.name}، الرقم الوزاري ${school.ministryNumber}، الزون ${school.zone}${school.district ? `، حي ${school.district}` : ""}`}
                              onMouseDown={(e) => {
                                e.preventDefault();
                                pickSchool(school);
                              }}
                              onClick={() => pickSchool(school)}
                              onMouseEnter={() => setActiveSchoolIndex(index)}
                              className={`block w-full px-3 py-2.5 text-start ${
                                index === activeSchoolIndex
                                  ? "bg-[var(--sage-soft)]"
                                  : "bg-[var(--surface)]"
                              }`}
                            >
                              <span className="block font-semibold leading-6">
                                {school.name}
                              </span>
                              <span className="mt-0.5 block text-sm text-[var(--dim)]">
                                <span className="num">
                                  الرقم الوزاري {school.ministryNumber}
                                </span>
                                {` · الزون ${school.zone} · `}
                                {school.district
                                  ? `حي ${school.district}`
                                  : "الحي غير متوفر في الدليل"}
                              </span>
                            </button>
                          </li>
                        ))}
                      </ul>
                    </>
                  )}
                </div>
              )}
              {schoolError ? (
                <p className="mt-1 text-sm text-[var(--danger)]">{schoolError}</p>
              ) : schoolFillNote ? (
                <p className="mt-1 text-sm font-semibold text-[var(--sage)]" role="status">
                  {schoolFillNote}
                </p>
              ) : (
                <p className="mt-1 text-xs text-[var(--dim)]">
                  أول ما تكتب تطلع المدارس المقترحة، والضغط على المدرسة
                  يعبّي الرقم الوزاري والزون والحي تلقائيًا.
                </p>
              )}
            </div>
            <div>
              <label htmlFor="ministry-number" className="mb-1 block text-sm font-semibold">
                الرقم الوزاري
              </label>
              <input
                {...FIELDS.saveForm.ministryNumber}
                id="ministry-number"
                value={ministryNumber}
                onChange={(e) => {
                  setMinistryNumber(e.target.value);
                  setSchoolFillNote("");
                  touch();
                }}
                placeholder="مثال: 32460"
                className="num w-full rounded-[var(--radius)] border border-[var(--border)] bg-[var(--bg)] px-3 py-2"
              />
            </div>
            <div>
              <label htmlFor="zone" className="mb-1 block text-sm font-semibold">
                الزون
              </label>
              <input
                {...FIELDS.saveForm.zone}
                id="zone"
                value={zone}
                onChange={(e) => {
                  setZone(e.target.value);
                  setSchoolFillNote("");
                  touch();
                }}
                placeholder="الزون"
                className="w-full rounded-[var(--radius)] border border-[var(--border)] bg-[var(--bg)] px-3 py-2"
              />
            </div>
            <div className="col-span-2 lg:col-span-1">
              <label htmlFor="district" className="mb-1 block text-sm font-semibold">
                الحي
              </label>
              <input
                {...FIELDS.saveForm.district}
                id="district"
                value={district}
                onChange={(e) => {
                  setDistrict(e.target.value);
                  setSchoolFillNote("");
                  touch();
                }}
                placeholder="الحي"
                className="w-full rounded-[var(--radius)] border border-[var(--border)] bg-[var(--bg)] px-3 py-2"
              />
            </div>
          </div>
        </section>

        <div className="lg:grid lg:grid-cols-[minmax(350px,430px)_1fr] lg:items-start lg:gap-6">
        {/* Item search — stays in place with its results while items are added */}
        <section aria-label="بحث البنود وإضافتها" className="mt-6 lg:sticky lg:top-4">
          <h2 className="text-lg font-bold">
            {replacingKey !== null ? "تغيير بند" : "إضافة بند"}
          </h2>
          {replacingKey !== null ? (
            <div
              className="mt-2 flex flex-wrap items-center gap-2 rounded-[var(--radius)] bg-[var(--sage-soft)] px-3 py-2 text-sm font-semibold text-[var(--sage)]"
              role="status"
            >
              <span>
                اختر البند البديل للصف{" "}
                {rows.findIndex((r) => r.clientKey === replacingKey) + 1} من
                نتائج البحث، وتبقى كميته وصوره وموضعه كما هي.
              </span>
              <button
                type="button"
                onClick={() => setReplacingKey(null)}
                className="rounded-lg border border-[var(--sage)] px-3 py-1 text-sm font-bold"
              >
                إلغاء التغيير
              </button>
            </div>
          ) : (
            <p className="mt-1 text-sm text-[var(--dim)]">
              اكتب الكمية يدويًا (تقبل الأعشار مثل 12.5) ثم «إضافة» — البحث
              ونتائجه يبقيان ظاهرين عشان تختار البند اللي بعده مباشرة.
            </p>
          )}
          <div className="mt-3 rounded-[var(--radius)] border-2 border-[var(--accent)] bg-[var(--surface)] p-3">
            <label htmlFor="item-search" className="sr-only">
              بحث عام في البنود
            </label>
            <input
              id="item-search"
              type="search"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              onFocus={(e) =>
                e.currentTarget.scrollIntoView({
                  behavior: "smooth",
                  block: "start",
                })
              }
              placeholder="اكتب البند هنا (بحث عام)… مثال: دهانات، مظلات، لوحة"
              className="w-full rounded-[var(--radius)] border border-[var(--border)] bg-[var(--bg)] px-4 py-3 text-base"
            />
            <div className="mt-3 flex flex-wrap gap-2" role="group" aria-label="تصفية البنود">
              {FILTERS.map((chip) => (
                <button
                  key={chip.value}
                  type="button"
                  onClick={() => setFilter(chip.value)}
                  aria-pressed={filter === chip.value}
                  className={`rounded-full px-2.5 py-1 text-[13px] font-semibold ${
                    filter === chip.value
                      ? "bg-[var(--accent)] text-[var(--on-accent)]"
                      : "border border-[var(--border)] bg-[var(--surface)]"
                  }`}
                >
                  {chip.label}
                </button>
              ))}
            </div>

            {(query.trim() || filter !== "all") && (
              <div className="mt-3">
                <p className="text-sm text-[var(--dim)]" role="status">
                  {results.length === 0
                    ? "ما لقينا بندًا يطابق بحثك، جرّب كلمة ثانية"
                    : `لقينا ${results.length} بندًا مطابقًا، وكلها معروضة تحت — مرّر القائمة لتشوفها كلها`}
                </p>
                {lastAdded && (
                  <p className="mt-1 rounded-lg bg-[var(--sage-soft)] px-3 py-1.5 text-sm font-semibold text-[var(--sage)]" role="status">
                    {lastAdded} · بنود النموذج الآن {rows.length} · الإجمالي {fmt(total)}
                  </p>
                )}
                <ul className="mt-2 max-h-[42dvh] divide-y divide-[var(--border)] overflow-y-auto overscroll-contain lg:max-h-[52dvh]">
                  {results.map((item) => {
                    const isOpen = expanded.has(item.id);
                    const added = addedCounts.get(item.id) ?? 0;
                    return (
                      <li key={item.id} className="flex gap-3 py-3">
                        <div className="min-w-0 flex-1">
                          <div className="flex flex-wrap items-center gap-2">
                            <SourceBadge source={item.source} />
                            {item.number && (
                              <span className="num text-sm font-semibold text-[var(--dim)]">
                                بند {item.number}
                              </span>
                            )}
                            {item.heading && (
                              <span className="rounded-full bg-[var(--sage-soft)] px-2 py-0.5 text-xs font-semibold text-[var(--sage)]">
                                عنوان رئيسي
                              </span>
                            )}
                            {added > 0 && (
                              <span className="rounded-full bg-[var(--sage-soft)] px-2 py-0.5 text-xs font-semibold text-[var(--sage)]">
                                مضاف ×{added}
                              </span>
                            )}
                          </div>
                          <p
                            className={`mt-1 leading-7 ${isOpen ? "" : "line-clamp-2"}`}
                          >
                            {item.description}
                          </p>
                          <p className="mt-1 text-sm text-[var(--dim)]">
                            {item.category}
                            {item.unit && ` · الوحدة: ${unitLabel(item.unit)}`}
                            {item.unitPrice !== null &&
                              ` · السعر الإفرادي: ${fmt(item.unitPrice)}`}
                          </p>
                          {item.description.length > 140 && (
                            <button
                              type="button"
                              onClick={() =>
                                setExpanded((prev) => {
                                  const next = new Set(prev);
                                  if (next.has(item.id)) next.delete(item.id);
                                  else next.add(item.id);
                                  return next;
                                })
                              }
                              className="mt-1 text-sm font-semibold text-[var(--sage)]"
                            >
                              {isOpen ? "إخفاء النص الكامل" : "عرض النص الكامل"}
                            </button>
                          )}
                        </div>
                        <div className="flex shrink-0 flex-col items-stretch gap-1.5">
                          {!item.heading && replacingKey === null && (
                            <>
                              <label
                                htmlFor={`add-qty-${item.id}`}
                                className="text-center text-xs font-semibold text-[var(--dim)]"
                              >
                                الكمية ({unitLabel(item.unit)})
                              </label>
                              <input
                                id={`add-qty-${item.id}`}
                                type="text"
                                inputMode="decimal"
                                dir="ltr"
                                value={addQty[item.id] ?? "1"}
                                onChange={(e) =>
                                  setAddQty((prev) => ({
                                    ...prev,
                                    [item.id]: e.target.value,
                                  }))
                                }
                                onFocus={(e) => e.target.select()}
                                onKeyDown={(e) => {
                                  if (e.key === "Enter") addItem(item);
                                }}
                                aria-label={`كمية بند ${item.number ?? ""} قبل الإضافة`}
                                className="num w-24 rounded-lg border border-[var(--border)] bg-[var(--bg)] px-2 py-2 text-center text-base font-bold"
                              />
                            </>
                          )}
                          <button
                            type="button"
                            onClick={() => addItem(item)}
                            aria-label={
                              replacingKey !== null
                                ? `اختيار بند ${item.number ?? ""} بديلًا ${item.description.slice(0, 40)}`
                                : `إضافة بند ${item.number ?? ""} ${item.description.slice(0, 40)}`
                            }
                            className="rounded-[var(--radius)] bg-[var(--accent)] px-4 py-2 text-sm font-bold text-[var(--on-accent)]"
                          >
                            {replacingKey !== null ? "اختيار كبديل" : "إضافة"}
                          </button>
                        </div>
                      </li>
                    );
                  })}
                </ul>
              </div>
            )}
          </div>
        </section>

        {/* Selected items */}
        <section aria-label="بنود النموذج" className="mt-6">
          <div className="flex flex-wrap items-baseline gap-2">
            <h2 className="text-lg font-bold">بنود النموذج</h2>
            <p className="text-sm text-[var(--dim)]">
              {rows.length} من {MAX_ITEMS} بندًا
              {pricedRows !== rows.length &&
                ` (${pricedRows} بسعر و${rows.length - pricedRows} عنوان)`}
            </p>
          </div>

          {rows.length === 0 ? (
            <div className="mt-3 rounded-[var(--radius)] border border-dashed border-[var(--border)] bg-[var(--surface)] px-4 py-10 text-center">
              <p className="font-semibold">النموذج فاضي لسه</p>
              <p className="mt-1 text-sm text-[var(--dim)]">
                ابحث فوق عن البند واضغط «إضافة»، وبيظهر هنا بتصنيفه ووحدته
                وسعره، وتقدر تعدّل كميته وترفق صوره.
              </p>
            </div>
          ) : (
            <ol className="mt-3 space-y-3">
              {rows.map((row, index) => {
                const qty = parseQty(row.quantity);
                const lineTotal =
                  row.unitPrice === null || Number.isNaN(qty)
                    ? null
                    : row.unitPrice * qty;
                const isOpen = expanded.has(row.clientKey);
                return (
                  <li
                    key={row.clientKey}
                    className={`rounded-[var(--radius)] border border-[var(--border)] p-4 ${
                      row.heading
                        ? "bg-[var(--sage-soft)]"
                        : "bg-[var(--surface)]"
                    }`}
                  >
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="num flex h-7 w-7 items-center justify-center rounded-full bg-[var(--accent)] text-sm font-bold text-[var(--on-accent)]">
                        {index + 1}
                      </span>
                      <SourceBadge source={row.source} />
                      {row.itemNumber && (
                        <span className="num text-sm font-semibold text-[var(--dim)]">
                          بند {row.itemNumber}
                        </span>
                      )}
                      <span className="text-sm text-[var(--dim)]">
                        {row.category}
                      </span>
                      {row.heading && (
                        <span className="text-sm font-semibold text-[var(--sage)]">
                          عنوان رئيسي
                        </span>
                      )}
                      <div className="ms-auto flex gap-1">
                        <button
                          type="button"
                          aria-label={`نقل البند ${index + 1} لأعلى`}
                          disabled={index === 0}
                          onClick={() => moveRow(index, -1)}
                          className="rounded-lg border border-[var(--border)] bg-[var(--surface)] px-2.5 py-1 text-sm disabled:opacity-30"
                        >
                          ↑
                        </button>
                        <button
                          type="button"
                          aria-label={`نقل البند ${index + 1} لأسفل`}
                          disabled={index === rows.length - 1}
                          onClick={() => moveRow(index, 1)}
                          className="rounded-lg border border-[var(--border)] bg-[var(--surface)] px-2.5 py-1 text-sm disabled:opacity-30"
                        >
                          ↓
                        </button>
                        <button
                          type="button"
                          aria-label={`تغيير بند الصف ${index + 1}`}
                          onClick={() => startReplace(row)}
                          className="rounded-lg border border-[var(--border)] bg-[var(--surface)] px-3 py-1 text-sm font-semibold"
                        >
                          تغيير البند
                        </button>
                        <button
                          type="button"
                          aria-label={`حذف البند ${index + 1}`}
                          onClick={() => removeRow(row)}
                          className="rounded-lg border border-[var(--border)] bg-[var(--surface)] px-3 py-1 text-sm font-semibold text-[var(--danger)]"
                        >
                          حذف
                        </button>
                      </div>
                    </div>

                    <p className={`mt-2 leading-7 ${isOpen ? "" : "line-clamp-3"}`}>
                      {row.description}
                    </p>
                    {row.description.length > 200 && (
                      <button
                        type="button"
                        onClick={() =>
                          setExpanded((prev) => {
                            const next = new Set(prev);
                            if (next.has(row.clientKey))
                              next.delete(row.clientKey);
                            else next.add(row.clientKey);
                            return next;
                          })
                        }
                        className="mt-1 text-sm font-semibold text-[var(--sage)]"
                      >
                        {isOpen ? "إخفاء النص الكامل" : "عرض النص الكامل"}
                      </button>
                    )}

                    {!row.heading && (
                      <div className="mt-3 flex flex-wrap items-start gap-x-5 gap-y-3">
                        <div>
                          <p className="text-xs font-semibold text-[var(--dim)]">
                            الوحدة
                          </p>
                          <p className="mt-1 font-semibold">
                            {unitLabel(row.unit)}
                          </p>
                        </div>
                        <div>
                          <p className="text-xs font-semibold text-[var(--dim)]">
                            السعر الإفرادي
                          </p>
                          <p className="num mt-1 font-semibold">
                            {fmt(row.unitPrice)}
                          </p>
                        </div>
                        <div className="min-w-52 flex-1 sm:max-w-72">
                          <label
                            htmlFor={`qty-${row.clientKey}`}
                            className="text-xs font-semibold text-[var(--dim)]"
                          >
                            الكمية — اكتبها يدويًا ({unitLabel(row.unit)})
                          </label>
                          <div className="mt-1 flex items-center gap-1">
                            <button
                              type="button"
                              aria-label={`إنقاص كمية البند ${index + 1}`}
                              onClick={() => {
                                const next = Math.max(
                                  0,
                                  (Number.isNaN(qty) ? 0 : qty) - 1,
                                );
                                setRows((prev) =>
                                  prev.map((r) =>
                                    r.clientKey === row.clientKey
                                      ? { ...r, quantity: String(next) }
                                      : r,
                                  ),
                                );
                                touch();
                              }}
                              className="rounded-lg border border-[var(--border)] bg-[var(--bg)] px-2.5 py-1 font-bold"
                            >
                              −
                            </button>
                            <input
                              id={`qty-${row.clientKey}`}
                              type="text"
                              inputMode="decimal"
                              value={row.quantity}
                              onChange={(e) => {
                                setRows((prev) =>
                                  prev.map((r) =>
                                    r.clientKey === row.clientKey
                                      ? { ...r, quantity: e.target.value }
                                      : r,
                                  ),
                                );
                                touch();
                              }}
                              aria-invalid={!(qty > 0)}
                              aria-label={`كمية البند ${index + 1} يدويًا`}
                              dir="ltr"
                              onFocus={(e) => e.target.select()}
                              className={`num w-full min-w-28 flex-1 rounded-lg border bg-[var(--bg)] px-3 py-2 text-center text-lg font-bold ${
                                qty > 0
                                  ? "border-[var(--border)]"
                                  : "border-[var(--danger)]"
                              }`}
                            />
                            <button
                              type="button"
                              aria-label={`زيادة كمية البند ${index + 1}`}
                              onClick={() => {
                                const next =
                                  (Number.isNaN(qty) ? 0 : qty) + 1;
                                setRows((prev) =>
                                  prev.map((r) =>
                                    r.clientKey === row.clientKey
                                      ? { ...r, quantity: String(next) }
                                      : r,
                                  ),
                                );
                                touch();
                              }}
                              className="rounded-lg border border-[var(--border)] bg-[var(--bg)] px-2.5 py-1 font-bold"
                            >
                              +
                            </button>
                          </div>
                          <p className="mt-1 text-xs text-[var(--dim)]">
                            اكتب الرقم مباشرة، ويقبل الأعشار مثل 12.5
                          </p>
                        </div>
                        <div>
                          <p className="text-xs font-semibold text-[var(--dim)]">
                            إجمالي البند
                          </p>
                          <p className="num mt-1 text-base font-bold">
                            {fmt(lineTotal)}
                          </p>
                        </div>
                      </div>
                    )}

                    {/* Photos: max 5 per item, grid expands with the
                        count (1 large, 2 side by side, 3 as 2+1,
                        4 as 2×2, 5 as 3+2) mirroring the Excel
                        «صور الأعمال» layout; object-contain, no crop. */}
                    <div className="mt-3 border-t border-[var(--border)] pt-3">
                      <div className="flex flex-wrap items-center gap-2">
                        <p className="text-sm font-semibold">
                          الصور
                          <span className="num mr-1 text-[var(--dim)]">
                            ({row.photos.length}/{MAX_PHOTOS_PER_ITEM})
                          </span>
                        </p>
                        {row.photos.length >= MAX_PHOTOS_PER_ITEM ? (
                          <span
                            className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface-alt)] px-3 py-1.5 text-sm font-semibold text-[var(--dim)]"
                            role="status"
                          >
                            اكتملت الصور — الحد الأقصى {MAX_PHOTOS_PER_ITEM}{" "}
                            لكل بند
                          </span>
                        ) : (
                          <label
                            className="cursor-pointer rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] px-3 py-1.5 text-sm font-semibold"
                            aria-label={`إرفاق صور للبند ${index + 1}`}
                          >
                            إرفاق صور
                            <input
                              type="file"
                              accept="image/*,.heic,.heif"
                              multiple
                              className="sr-only"
                              aria-label={`اختيار صور البند ${index + 1}`}
                              onChange={(e) => {
                                void attachPhotos(row, e.target.files);
                                e.target.value = "";
                              }}
                            />
                          </label>
                        )}
                        <span className="text-xs text-[var(--dim)]">
                          بحد أقصى {MAX_PHOTOS_PER_ITEM} صور، وتظهر بمكانها
                          في عمود «صور الأعمال» عند تصدير Excel
                          {row.photos.some((p) => p.pending) &&
                            " · صور جديدة تُحفظ مع حفظ النموذج"}
                        </span>
                      </div>
                      {row.photos.length > 0 && (
                        <ul
                          className={`mt-2 grid gap-2 ${
                            row.photos.length === 1
                              ? "max-w-sm grid-cols-1"
                              : row.photos.length === 2 ||
                                  row.photos.length === 4
                                ? "max-w-lg grid-cols-2"
                                : "grid-cols-3"
                          }`}
                        >
                          {row.photos.map((photo, photoIndex) => (
                            <li
                              key={photo.key}
                              className={`relative ${
                                row.photos.length === 1
                                  ? "h-44"
                                  : row.photos.length === 3 &&
                                      photoIndex === 2
                                    ? "col-span-2 mx-auto h-32 w-1/2"
                                    : row.photos.length <= 2 ||
                                        row.photos.length === 4
                                      ? "h-32"
                                      : "h-28"
                              }`}
                            >
                              <button
                                type="button"
                                onClick={() => setLightbox(photo.url)}
                                aria-label={`تكبير الصورة ${photoIndex + 1} من البند ${index + 1}`}
                                className="block h-full w-full overflow-hidden rounded-lg border border-[var(--border)] bg-[var(--surface-alt)]"
                              >
                                <img
                                  src={photo.url}
                                  alt={`صورة ${photoIndex + 1} مرفقة بالبند ${index + 1}`}
                                  className="h-full w-full object-contain"
                                />
                              </button>
                              <button
                                type="button"
                                aria-label={`حذف الصورة ${photoIndex + 1} من البند ${index + 1}`}
                                onClick={() => removePhoto(row, photo)}
                                className="absolute -top-2 -left-2 flex h-7 w-7 items-center justify-center rounded-full bg-[var(--danger)] text-sm font-bold text-white"
                              >
                                ×
                              </button>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                  </li>
                );
              })}
            </ol>
          )}
        </section>
        </div>
      </main>

      {/* Sticky summary + save */}
      <div className="no-print fixed inset-x-0 bottom-0 z-40 border-t border-[var(--border)] bg-[var(--surface)]">
        <div className="mx-auto flex w-full max-w-5xl flex-wrap items-center gap-3 px-4 py-3 pb-safe">
          <div>
            <p className="text-xs font-semibold text-[var(--dim)]">
              الإجمالي العام · {rows.length} بندًا
            </p>
            <p className="num text-xl font-bold leading-6">{fmt(total)}</p>
          </div>
          {dirty && (
            <span className="rounded-full bg-[var(--danger-soft)] px-2.5 py-1 text-xs font-semibold text-[var(--danger)]">
              غير محفوظ
            </span>
          )}
          <button
            type="button"
            onClick={() => void save()}
            disabled={busy}
            className="ms-auto rounded-[var(--radius)] bg-[var(--accent)] px-6 py-3 text-base font-bold text-[var(--on-accent)] disabled:opacity-40"
          >
            {busy ? "جارٍ الحفظ…" : "حفظ النموذج"}
          </button>
        </div>
      </div>

      {/* Toast */}
      {toast && (
        <div
          role="status"
          className={`no-print fixed inset-x-4 bottom-24 z-50 mx-auto max-w-md rounded-[var(--radius)] px-4 py-3 text-center text-sm font-semibold shadow-lg ${
            toast.kind === "ok"
              ? "bg-[var(--sage)] text-white"
              : "bg-[var(--danger)] text-white"
          }`}
        >
          {toast.text}
        </div>
      )}

      {/* Confirm dialog */}
      {confirm && (
        <div
          className="no-print fixed inset-0 z-50 flex items-end justify-center bg-black/50 p-4 sm:items-center"
          role="dialog"
          aria-modal="true"
          aria-label={confirm.title}
        >
          <div className="w-full max-w-sm rounded-[var(--radius)] bg-[var(--surface)] p-5 text-[var(--text)]">
            <h3 className="text-lg font-bold">{confirm.title}</h3>
            <p className="mt-2 text-sm leading-6 text-[var(--dim)]">
              {confirm.body}
            </p>
            <div className="mt-4 flex gap-2">
              <button
                type="button"
                onClick={() => {
                  confirm.onConfirm();
                  setConfirm(null);
                }}
                className="flex-1 rounded-[var(--radius)] bg-[var(--danger)] px-4 py-2.5 font-bold text-white"
              >
                {confirm.actionLabel}
              </button>
              <button
                type="button"
                onClick={() => setConfirm(null)}
                className="flex-1 rounded-[var(--radius)] border border-[var(--border)] px-4 py-2.5 font-semibold"
              >
                إلغاء
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Lightbox */}
      {lightbox && (
        <div
          className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/85 p-4"
          role="dialog"
          aria-modal="true"
          aria-label="عرض الصورة مكبرة"
          onClick={() => setLightbox(null)}
        >
          <img
            src={lightbox}
            alt="صورة البند مكبرة"
            className="max-h-full max-w-full rounded-lg object-contain"
          />
          <button
            type="button"
            aria-label="إغلاق الصورة"
            onClick={() => setLightbox(null)}
            className="absolute top-4 left-4 flex h-10 w-10 items-center justify-center rounded-full bg-white text-lg font-bold text-black"
          >
            ×
          </button>
        </div>
      )}
    </div>
  );
}

function PrintSheet(props: {
  schoolName: string;
  ministryNumber: string;
  zone: string;
  district: string;
  rows: RowState[];
  total: number;
  onBack: () => void;
  onPhoto: (url: string) => void;
  lightbox: string | null;
  onCloseLightbox: () => void;
}) {
  const { rows, total } = props;
  return (
    <div dir="rtl" className="min-h-screen bg-[var(--bg)] text-[var(--text)]">
      <SafeAreaTopScrim backgroundColor="var(--bg)" />
      <div className="no-print mx-auto flex w-full max-w-4xl flex-wrap items-center gap-2 px-4 pt-4">
        <button
          type="button"
          onClick={props.onBack}
          className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] px-4 py-2 text-sm font-semibold"
        >
          رجوع للتعديل
        </button>
        <p className="text-sm text-[var(--dim)]">
          هذا عرض الطباعة المرتب؛ اطبعه من متصفحك أو جهازك (مشاركة ← طباعة).
        </p>
      </div>

      <div
        id="print-sheet"
        className="mx-auto my-4 w-full max-w-4xl rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-5 sm:p-8"
      >
        <h1 className="text-center text-2xl font-bold">نموذج أعمال المدرسة</h1>
        <dl className="mt-5 grid grid-cols-2 gap-3 border-y-2 border-[var(--accent)] py-4 lg:grid-cols-4">
          {[
            ["اسم المدرسة", props.schoolName],
            ["الرقم الوزاري", props.ministryNumber],
            ["الزون", props.zone],
            ["الحي", props.district],
          ].map(([label, value]) => (
            <div key={label}>
              <dt className="text-sm font-semibold text-[var(--dim)]">{label}</dt>
              <dd className="mt-0.5 font-bold">{value || "—"}</dd>
            </div>
          ))}
        </dl>

        <div className="mt-5 overflow-x-auto">
          <table className="w-full min-w-[720px] border-collapse text-sm">
            <thead>
              <tr className="border-b-2 border-[var(--accent)] text-right">
                <th className="py-2 pe-2 font-bold">م</th>
                <th className="py-2 pe-2 font-bold">البند</th>
                <th className="py-2 pe-2 font-bold">المصدر</th>
                <th className="py-2 pe-2 font-bold">تصنيف الأعمال</th>
                <th className="py-2 pe-2 font-bold">الوحدة</th>
                <th className="py-2 pe-2 font-bold">الكمية</th>
                <th className="py-2 pe-2 font-bold">السعر الإفرادي</th>
                <th className="py-2 font-bold">الإجمالي</th>
              </tr>
            </thead>
            <tbody>
              {rows.map((row, index) => {
                const qty = parseQty(row.quantity);
                return (
                  <tr
                    key={row.clientKey}
                    className="border-b border-[var(--border)] align-top"
                  >
                    <td className="num py-3 pe-2">{index + 1}</td>
                    <td className="py-3 pe-2 leading-6">
                      {row.itemNumber && (
                        <span className="num font-semibold">
                          ({row.itemNumber}){" "}
                        </span>
                      )}
                      {row.description}
                      {row.photos.length > 0 && (
                        <span className="mt-2 flex flex-wrap gap-2">
                          {row.photos.map((photo) => (
                            <button
                              key={photo.key}
                              type="button"
                              onClick={() => props.onPhoto(photo.url)}
                              aria-label="تكبير صورة البند"
                              className="no-print-btn overflow-hidden rounded border border-[var(--border)]"
                            >
                              <img
                                src={photo.url}
                                alt={`صورة البند ${index + 1}`}
                                className="h-20 w-24 bg-white object-contain"
                              />
                            </button>
                          ))}
                        </span>
                      )}
                    </td>
                    <td className="py-3 pe-2">
                      {row.source === "contract" ? "تعاقدي" : "إضافي IFM"}
                    </td>
                    <td className="py-3 pe-2">{row.category}</td>
                    <td className="py-3 pe-2">{unitLabel(row.unit)}</td>
                    <td className="num py-3 pe-2">
                      {row.heading ? "—" : fmt(qty)}
                    </td>
                    <td className="num py-3 pe-2">{fmt(row.unitPrice)}</td>
                    <td className="num py-3 font-semibold">
                      {row.unitPrice === null
                        ? "—"
                        : fmt(row.unitPrice * (Number.isNaN(qty) ? 0 : qty))}
                    </td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot>
              <tr className="border-t-2 border-[var(--accent)]">
                <td colSpan={7} className="py-3 text-left font-bold">
                  الإجمالي العام
                </td>
                <td className="num py-3 text-base font-bold">{fmt(total)}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>

      {props.lightbox && (
        <div
          className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/85 p-4"
          role="dialog"
          aria-modal="true"
          aria-label="عرض الصورة مكبرة"
          onClick={props.onCloseLightbox}
        >
          <img
            src={props.lightbox}
            alt="صورة البند مكبرة"
            className="max-h-full max-w-full rounded-lg object-contain"
          />
          <button
            type="button"
            aria-label="إغلاق الصورة"
            onClick={props.onCloseLightbox}
            className="absolute top-4 left-4 flex h-10 w-10 items-center justify-center rounded-full bg-white text-lg font-bold text-black"
          >
            ×
          </button>
        </div>
      )}
    </div>
  );
}
