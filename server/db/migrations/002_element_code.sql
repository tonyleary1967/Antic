-- 18/12/2026: Elements gets an optional Code (the business's own element code), matched first by the product structure import.
ALTER TABLE app.elements ADD COLUMN IF NOT EXISTS "code" text;
