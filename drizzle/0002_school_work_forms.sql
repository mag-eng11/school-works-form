DROP TABLE entry_details;
--> statement-breakpoint
DROP TABLE entries;
--> statement-breakpoint
CREATE TABLE forms (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  school_name TEXT NOT NULL DEFAULT '',
  ministry_number TEXT NOT NULL DEFAULT '',
  zone TEXT NOT NULL DEFAULT '',
  district TEXT NOT NULL DEFAULT '',
  created_at INTEGER NOT NULL,
  updated_at INTEGER NOT NULL
);
--> statement-breakpoint
CREATE TABLE form_items (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  form_id INTEGER NOT NULL,
  catalog_id TEXT NOT NULL,
  source TEXT NOT NULL,
  item_number TEXT,
  category TEXT NOT NULL,
  description TEXT NOT NULL,
  unit TEXT,
  unit_price REAL,
  quantity REAL NOT NULL DEFAULT 1,
  sort_order INTEGER NOT NULL DEFAULT 0
);
--> statement-breakpoint
CREATE TABLE item_photos (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  item_id INTEGER NOT NULL,
  blob_key TEXT NOT NULL,
  file_name TEXT NOT NULL DEFAULT '',
  created_at INTEGER NOT NULL
);
