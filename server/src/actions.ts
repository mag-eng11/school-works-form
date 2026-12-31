// Actions for «نموذج أعمال المدرسة» — the professional front-end for the
// user's school work sheet. The item catalog (49 contractual + 35
// additional IFM items) ships with the client, extracted verbatim from
// the spreadsheet.
//
// Persistence goes through the `FormRepository` data layer
// (`repository.ts`): saved forms, their item rows and per-item photos
// live in the artifact's database + blob storage today, and the storage
// engine can be swapped for an external database there without touching
// these actions or the UI. See README.md.

import { defineAction, z, type ActionsModule } from "@hatch/space-sdk";
import { CATALOG } from "./catalog";
import { createFormRepository } from "./repository";

const MAX_ITEMS = 200;

const CATALOG_BY_ID = new Map(CATALOG.map((item) => [item.id, item]));

/** Every saved row must match the catalog item its catalogId names —
 *  source, number, category, description, unit and unit price exactly.
 *  A drifted or tampered price/description is rejected, never stored. */
function assertRowsMatchCatalog(
  items: {
    catalogId: string;
    source: "contract" | "additional";
    itemNumber: string | null;
    category: string;
    description: string;
    unit: string | null;
    unitPrice: number | null;
  }[],
) {
  for (const item of items) {
    const catalogItem = CATALOG_BY_ID.get(item.catalogId);
    if (
      !catalogItem ||
      catalogItem.source !== item.source ||
      catalogItem.number !== item.itemNumber ||
      catalogItem.category !== item.category ||
      catalogItem.description !== item.description ||
      catalogItem.unit !== item.unit ||
      catalogItem.unitPrice !== item.unitPrice
    ) {
      throw new Error(
        `بيانات البند ${item.catalogId} لا تطابق الكتالوج المعتمد، أعد اختيار البند من البحث ثم احفظ`,
      );
    }
  }
}

const itemInput = z.object({
  clientKey: z.string().min(1).max(64),
  id: z.number().int().positive().nullable(),
  catalogId: z.string().min(1).max(32),
  source: z.enum(["contract", "additional"]),
  itemNumber: z.string().max(16).nullable(),
  category: z.string().min(1).max(120),
  description: z.string().min(1).max(4000),
  unit: z.string().max(40).nullable(),
  unitPrice: z.number().min(0).max(100_000_000).nullable(),
  quantity: z.number().positive().max(1_000_000),
});

const photoOut = z.object({
  id: z.number(),
  url: z.string(),
  fileName: z.string(),
});

const itemOut = z.object({
  id: z.number(),
  catalogId: z.string(),
  source: z.enum(["contract", "additional"]),
  itemNumber: z.string().nullable(),
  category: z.string(),
  description: z.string(),
  unit: z.string().nullable(),
  unitPrice: z.number().nullable(),
  quantity: z.number(),
  photos: z.array(photoOut),
});

export const Actions = {
  listForms: defineAction({
    description:
      "Lists saved school work forms, newest updated first, with item counts and totals.",
    request: z.object({}),
    response: z.object({
      forms: z.array(
        z.object({
          id: z.number(),
          schoolName: z.string(),
          ministryNumber: z.string(),
          zone: z.string(),
          district: z.string(),
          itemCount: z.number(),
          total: z.number(),
          updatedAt: z.string(),
        }),
      ),
    }),
    async handler(ctx) {
      return { forms: await createFormRepository(ctx).listForms() };
    },
  }),

  getForm: defineAction({
    description:
      "Loads one saved form with its item rows and photo URLs, in row order.",
    request: z.object({ id: z.number().int().positive() }),
    response: z.object({
      form: z
        .object({
          id: z.number(),
          schoolName: z.string(),
          ministryNumber: z.string(),
          zone: z.string(),
          district: z.string(),
          updatedAt: z.string(),
          items: z.array(itemOut),
        })
        .nullable(),
    }),
    async handler(ctx, args) {
      return { form: await createFormRepository(ctx).getForm(args.id) };
    },
  }),

  saveForm: defineAction({
    description:
      "Creates or updates a form and its item rows (max 200), rejecting any row whose data does not exactly match its catalog item, preserving existing row ids so attached photos stay linked; removed rows lose their photos. Returns the form id and the clientKey-to-row-id mapping.",
    request: z.object({
      id: z.number().int().positive().nullable(),
      schoolName: z.string().trim().max(160),
      ministryNumber: z.string().trim().max(40),
      zone: z.string().trim().max(80),
      district: z.string().trim().max(80),
      items: z.array(itemInput).max(MAX_ITEMS),
    }),
    response: z.object({
      id: z.number(),
      rows: z.array(
        z.object({ clientKey: z.string(), itemId: z.number() }),
      ),
    }),
    async handler(ctx, args) {
      assertRowsMatchCatalog(args.items);
      const result = await createFormRepository(ctx).saveForm(args);
      ctx.invalidateQueries();
      return result;
    },
  }),

  deleteForm: defineAction({
    description: "Deletes a saved form with all its item rows and photos.",
    request: z.object({ id: z.number().int().positive() }),
    response: z.object({ ok: z.boolean() }),
    async handler(ctx, args) {
      await createFormRepository(ctx).deleteForm(args.id);
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  addPhoto: defineAction({
    description:
      "Attaches one photo (base64 JPEG/PNG/WebP) to a saved item row, at most 5 photos per item, and returns its URL.",
    request: z.object({
      itemId: z.number().int().positive(),
      dataBase64: z.string().min(1).max(14_000_000),
      mimeType: z.enum(["image/jpeg", "image/png", "image/webp"]),
      fileName: z.string().max(200).default(""),
    }),
    response: z.object({ photo: photoOut }),
    async handler(ctx, args) {
      const photo = await createFormRepository(ctx).addPhoto(args);
      ctx.invalidateQueries();
      return { photo };
    },
  }),

  deletePhoto: defineAction({
    description: "Removes one attached photo from its item row.",
    request: z.object({ photoId: z.number().int().positive() }),
    response: z.object({ ok: z.boolean() }),
    async handler(ctx, args) {
      await createFormRepository(ctx).deletePhoto(args.photoId);
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),
} satisfies ActionsModule;
