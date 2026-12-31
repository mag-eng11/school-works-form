// Drizzle schema for «نموذج أعمال المدرسة».
//
// A saved form holds the school fields from the sheet (اسم المدرسة، الرقم
// الوزاري، الزون، الحي) plus up to 200 item rows. Each row snapshots the
// catalog item it came from (number, category, description, unit, unit
// price) so a saved form stays exactly as filled even if the catalog is
// later replaced. Photos live in blob storage; only their keys are here.

import { integer, real, sqliteTable, text } from "drizzle-orm/sqlite-core";

export const forms = sqliteTable("forms", {
  id: integer("id").primaryKey({ autoIncrement: true }),
  schoolName: text("school_name").notNull().default(""),
  ministryNumber: text("ministry_number").notNull().default(""),
  zone: text("zone").notNull().default(""),
  district: text("district").notNull().default(""),
  createdAt: integer("created_at", { mode: "timestamp_ms" })
    .notNull()
    .$defaultFn(() => new Date()),
  updatedAt: integer("updated_at", { mode: "timestamp_ms" })
    .notNull()
    .$defaultFn(() => new Date()),
});

export const formItems = sqliteTable("form_items", {
  id: integer("id").primaryKey({ autoIncrement: true }),
  formId: integer("form_id").notNull(),
  catalogId: text("catalog_id").notNull(),
  source: text("source", { enum: ["contract", "additional"] }).notNull(),
  itemNumber: text("item_number"),
  category: text("category").notNull(),
  description: text("description").notNull(),
  unit: text("unit"),
  unitPrice: real("unit_price"),
  quantity: real("quantity").notNull().default(1),
  sortOrder: integer("sort_order").notNull().default(0),
});

export const itemPhotos = sqliteTable("item_photos", {
  id: integer("id").primaryKey({ autoIncrement: true }),
  itemId: integer("item_id").notNull(),
  blobKey: text("blob_key").notNull(),
  fileName: text("file_name").notNull().default(""),
  createdAt: integer("created_at", { mode: "timestamp_ms" })
    .notNull()
    .$defaultFn(() => new Date()),
});
