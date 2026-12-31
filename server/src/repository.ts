// Data layer for «نموذج أعمال المدرسة».
//
// The UI and the actions in `actions.ts` depend only on the
// `FormRepository` interface below — never on a concrete database.
// Today `createFormRepository` returns the Space implementation, which
// stores forms/items in the artifact's own database (`ctx.db`, SQLite)
// and photos in blob storage (`ctx.blobs`), so saved forms survive
// closing the page with no external account or secret.
//
// To move to an external database later (e.g. Postgres/Supabase/Neon in
// a standalone deployment), implement `FormRepository` against that
// database — the tables map 1:1 to `schema.ts` (forms, form_items,
// item_photos; photos become object-storage keys) — and return it from
// `createFormRepository` when its connection settings are present.
// The environment variables that implementation should read are
// documented in README.md; no secret belongs in this repo.

import type { Ctx } from "@hatch/space-sdk";
import { asc, desc, eq, inArray } from "drizzle-orm";
import * as schema from "./schema";

export type ItemSource = "contract" | "additional";

/** Hard cap the user asked for: at most 5 photos per item. Enforced
 *  here on the server as well as in the attach UI and Excel export, so
 *  a sixth photo can never be stored. */
export const MAX_PHOTOS_PER_ITEM = 5;

export interface FormSummary {
  id: number;
  schoolName: string;
  ministryNumber: string;
  zone: string;
  district: string;
  itemCount: number;
  total: number;
  updatedAt: string;
}

export interface PhotoRecord {
  id: number;
  url: string;
  fileName: string;
}

export interface FormItemRecord {
  id: number;
  catalogId: string;
  source: ItemSource;
  itemNumber: string | null;
  category: string;
  description: string;
  unit: string | null;
  unitPrice: number | null;
  quantity: number;
  photos: PhotoRecord[];
}

export interface FormRecord {
  id: number;
  schoolName: string;
  ministryNumber: string;
  zone: string;
  district: string;
  updatedAt: string;
  items: FormItemRecord[];
}

export interface SaveItemInput {
  clientKey: string;
  id: number | null;
  catalogId: string;
  source: ItemSource;
  itemNumber: string | null;
  category: string;
  description: string;
  unit: string | null;
  unitPrice: number | null;
  quantity: number;
}

export interface SaveFormInput {
  id: number | null;
  schoolName: string;
  ministryNumber: string;
  zone: string;
  district: string;
  items: SaveItemInput[];
}

export interface SaveFormResult {
  id: number;
  rows: { clientKey: string; itemId: number }[];
}

export interface AddPhotoInput {
  itemId: number;
  dataBase64: string;
  mimeType: "image/jpeg" | "image/png" | "image/webp";
  fileName: string;
}

/** Storage contract for saved forms. Swap the implementation, keep the UI. */
export interface FormRepository {
  listForms(): Promise<FormSummary[]>;
  getForm(id: number): Promise<FormRecord | null>;
  saveForm(input: SaveFormInput): Promise<SaveFormResult>;
  deleteForm(id: number): Promise<void>;
  addPhoto(input: AddPhotoInput): Promise<PhotoRecord>;
  deletePhoto(photoId: number): Promise<void>;
}

/** Current engine: the artifact's built-in database + blob storage. */
export function createFormRepository(ctx: Ctx): FormRepository {
  const db = ctx.db<typeof schema>();

  async function deleteItemPhotos(itemIds: number[]) {
    if (itemIds.length === 0) return;
    const photos = await db
      .select()
      .from(schema.itemPhotos)
      .where(inArray(schema.itemPhotos.itemId, itemIds));
    for (const photo of photos) {
      await ctx.blobs.delete(photo.blobKey).catch(() => undefined);
    }
    await db
      .delete(schema.itemPhotos)
      .where(inArray(schema.itemPhotos.itemId, itemIds));
  }

  return {
    async listForms() {
      const forms = await db
        .select()
        .from(schema.forms)
        .orderBy(desc(schema.forms.updatedAt));
      const items = await db.select().from(schema.formItems);
      return forms.map((form) => {
        const own = items.filter((item) => item.formId === form.id);
        return {
          id: form.id,
          schoolName: form.schoolName,
          ministryNumber: form.ministryNumber,
          zone: form.zone,
          district: form.district,
          itemCount: own.length,
          total: own.reduce(
            (sum, item) => sum + (item.unitPrice ?? 0) * item.quantity,
            0,
          ),
          updatedAt: form.updatedAt.toISOString(),
        };
      });
    },

    async getForm(id) {
      const [form] = await db
        .select()
        .from(schema.forms)
        .where(eq(schema.forms.id, id));
      if (!form) return null;
      const items = await db
        .select()
        .from(schema.formItems)
        .where(eq(schema.formItems.formId, form.id))
        .orderBy(asc(schema.formItems.sortOrder), asc(schema.formItems.id));
      const photos =
        items.length === 0
          ? []
          : await db
              .select()
              .from(schema.itemPhotos)
              .where(
                inArray(
                  schema.itemPhotos.itemId,
                  items.map((item) => item.id),
                ),
              )
              .orderBy(asc(schema.itemPhotos.id));
      const photoOuts = await Promise.all(
        photos.map(async (photo) => ({
          id: photo.id,
          itemId: photo.itemId,
          url: await ctx.blobs.getUrl(photo.blobKey),
          fileName: photo.fileName,
        })),
      );
      return {
        id: form.id,
        schoolName: form.schoolName,
        ministryNumber: form.ministryNumber,
        zone: form.zone,
        district: form.district,
        updatedAt: form.updatedAt.toISOString(),
        items: items.map((item) => ({
          id: item.id,
          catalogId: item.catalogId,
          source: item.source,
          itemNumber: item.itemNumber,
          category: item.category,
          description: item.description,
          unit: item.unit,
          unitPrice: item.unitPrice,
          quantity: item.quantity,
          photos: photoOuts
            .filter((photo) => photo.itemId === item.id)
            .map(({ id: photoId, url, fileName }) => ({
              id: photoId,
              url,
              fileName,
            })),
        })),
      };
    },

    async saveForm(input) {
      const now = new Date();
      let formId = input.id;
      if (formId === null) {
        const [inserted] = await db
          .insert(schema.forms)
          .values({
            schoolName: input.schoolName,
            ministryNumber: input.ministryNumber,
            zone: input.zone,
            district: input.district,
            createdAt: now,
            updatedAt: now,
          })
          .returning();
        if (!inserted) throw new Error("تعذّر إنشاء النموذج");
        formId = inserted.id;
      } else {
        const [existing] = await db
          .select()
          .from(schema.forms)
          .where(eq(schema.forms.id, formId));
        if (!existing) throw new Error("النموذج غير موجود، ربما حُذف");
        await db
          .update(schema.forms)
          .set({
            schoolName: input.schoolName,
            ministryNumber: input.ministryNumber,
            zone: input.zone,
            district: input.district,
            updatedAt: now,
          })
          .where(eq(schema.forms.id, formId));
      }

      const existingItems = await db
        .select()
        .from(schema.formItems)
        .where(eq(schema.formItems.formId, formId));
      const existingIds = new Set(existingItems.map((item) => item.id));
      const keptIds = new Set<number>();
      const rows: { clientKey: string; itemId: number }[] = [];

      for (const [index, item] of input.items.entries()) {
        const values = {
          formId,
          catalogId: item.catalogId,
          source: item.source,
          itemNumber: item.itemNumber,
          category: item.category,
          description: item.description,
          unit: item.unit,
          unitPrice: item.unitPrice,
          quantity: item.quantity,
          sortOrder: index,
        };
        if (item.id !== null && existingIds.has(item.id)) {
          await db
            .update(schema.formItems)
            .set(values)
            .where(eq(schema.formItems.id, item.id));
          keptIds.add(item.id);
          rows.push({ clientKey: item.clientKey, itemId: item.id });
        } else {
          const [inserted] = await db
            .insert(schema.formItems)
            .values(values)
            .returning();
          if (!inserted) throw new Error("تعذّر حفظ أحد البنود");
          keptIds.add(inserted.id);
          rows.push({ clientKey: item.clientKey, itemId: inserted.id });
        }
      }

      const removedIds = existingItems
        .map((item) => item.id)
        .filter((id) => !keptIds.has(id));
      if (removedIds.length > 0) {
        await deleteItemPhotos(removedIds);
        await db
          .delete(schema.formItems)
          .where(inArray(schema.formItems.id, removedIds));
      }

      return { id: formId, rows };
    },

    async deleteForm(id) {
      const items = await db
        .select()
        .from(schema.formItems)
        .where(eq(schema.formItems.formId, id));
      await deleteItemPhotos(items.map((item) => item.id));
      await db
        .delete(schema.formItems)
        .where(eq(schema.formItems.formId, id));
      await db.delete(schema.forms).where(eq(schema.forms.id, id));
    },

    async addPhoto(input) {
      const [item] = await db
        .select()
        .from(schema.formItems)
        .where(eq(schema.formItems.id, input.itemId));
      if (!item) throw new Error("البند غير موجود، احفظ النموذج أولًا");
      const existing = await db
        .select()
        .from(schema.itemPhotos)
        .where(eq(schema.itemPhotos.itemId, input.itemId));
      if (existing.length >= MAX_PHOTOS_PER_ITEM) {
        throw new Error(
          `الحد الأقصى ${MAX_PHOTOS_PER_ITEM} صور لكل بند، احذف صورة أولًا إذا تبي تستبدلها`,
        );
      }
      const ext =
        input.mimeType === "image/png"
          ? "png"
          : input.mimeType === "image/webp"
            ? "webp"
            : "jpg";
      const key = `photos/${input.itemId}/${crypto.randomUUID()}.${ext}`;
      const bytes = Uint8Array.from(atob(input.dataBase64), (ch) =>
        ch.charCodeAt(0),
      );
      await ctx.blobs.put(key, bytes, { contentType: input.mimeType });
      const [inserted] = await db
        .insert(schema.itemPhotos)
        .values({
          itemId: input.itemId,
          blobKey: key,
          fileName: input.fileName,
        })
        .returning();
      if (!inserted) throw new Error("تعذّر حفظ الصورة");
      return {
        id: inserted.id,
        url: await ctx.blobs.getUrl(key),
        fileName: inserted.fileName,
      };
    },

    async deletePhoto(photoId) {
      const [photo] = await db
        .select()
        .from(schema.itemPhotos)
        .where(eq(schema.itemPhotos.id, photoId));
      if (photo) {
        await ctx.blobs.delete(photo.blobKey).catch(() => undefined);
        await db
          .delete(schema.itemPhotos)
          .where(eq(schema.itemPhotos.id, photoId));
      }
    },
  };
}
