-- =============================================================================
-- India Automotives Warehouse Incentive Tracker
-- ONE-TIME MIGRATION: Single-Warehouse -> Multi-Warehouse
-- Run this once in the Supabase SQL Editor.
-- Safe to re-run (idempotent) & preserves 100% of existing data under 'MAIN'.
-- =============================================================================

-- 1. Create warehouses master table
CREATE TABLE IF NOT EXISTS warehouses (
    id          BIGSERIAL PRIMARY KEY,
    code        TEXT UNIQUE NOT NULL,
    name        TEXT UNIQUE NOT NULL,
    location    TEXT DEFAULT '',
    is_active   BOOLEAN NOT NULL DEFAULT TRUE,
    notes       TEXT DEFAULT '',
    created_at  TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

-- Seed default warehouse for all existing data
INSERT INTO warehouses (code, name, location, is_active, notes)
VALUES ('MAIN', 'Main Warehouse', '', TRUE, 'Default warehouse (existing data)')
ON CONFLICT (code) DO NOTHING;

-- 2. Add warehouse_code column to fact/lookup tables (existing rows get 'MAIN')
ALTER TABLE raw_data       ADD COLUMN IF NOT EXISTS warehouse_code TEXT NOT NULL DEFAULT 'MAIN';
ALTER TABLE bill_data      ADD COLUMN IF NOT EXISTS warehouse_code TEXT NOT NULL DEFAULT 'MAIN';
ALTER TABLE stock_transfer ADD COLUMN IF NOT EXISTS warehouse_code TEXT NOT NULL DEFAULT 'MAIN';
ALTER TABLE stock_data     ADD COLUMN IF NOT EXISTS warehouse_code TEXT NOT NULL DEFAULT 'MAIN';

-- Indexes for fast per-warehouse reads & safe scoped deletes
CREATE INDEX IF NOT EXISTS idx_raw_data_wh       ON raw_data (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_raw_data_wh_bill  ON raw_data (warehouse_code, bill_no);
CREATE INDEX IF NOT EXISTS idx_raw_data_wh_tkt   ON raw_data (warehouse_code, ticket_no);
CREATE INDEX IF NOT EXISTS idx_bill_data_wh      ON bill_data (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_bill_data_wh_doc  ON bill_data (warehouse_code, doc_no);
CREATE INDEX IF NOT EXISTS idx_stock_trf_wh      ON stock_transfer (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_stock_trf_wh_doc  ON stock_transfer (warehouse_code, doc_no);
CREATE INDEX IF NOT EXISTS idx_stock_data_wh     ON stock_data (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_stock_data_wh_pt  ON stock_data (warehouse_code, part_num);

-- 3. config: switch primary key from (parameter) -> (warehouse_code, parameter)
ALTER TABLE config ADD COLUMN IF NOT EXISTS warehouse_code TEXT NOT NULL DEFAULT 'MAIN';

DO $$
BEGIN
    IF EXISTS (
        SELECT 1
        FROM information_schema.table_constraints tc
        JOIN information_schema.key_column_usage kcu
          ON tc.constraint_name = kcu.constraint_name
         AND tc.table_name = kcu.table_name
        WHERE tc.table_name = 'config'
          AND tc.constraint_type = 'PRIMARY KEY'
          AND NOT EXISTS (
              SELECT 1
              FROM information_schema.key_column_usage k2
              WHERE k2.constraint_name = tc.constraint_name
                AND k2.table_name = 'config'
                AND k2.column_name = 'warehouse_code'
          )
    ) THEN
        ALTER TABLE config DROP CONSTRAINT config_pkey;
        ALTER TABLE config ADD CONSTRAINT config_pkey PRIMARY KEY (warehouse_code, parameter);
    END IF;
END $$;

-- 4. floor_config: switch unique constraint from (floor) -> (warehouse_code, floor)
ALTER TABLE floor_config ADD COLUMN IF NOT EXISTS warehouse_code TEXT NOT NULL DEFAULT 'MAIN';
CREATE INDEX IF NOT EXISTS idx_floor_config_wh ON floor_config (warehouse_code);

DO $$
BEGIN
    IF EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conrelid = 'floor_config'::regclass
          AND conname = 'floor_config_floor_key'
    ) THEN
        ALTER TABLE floor_config DROP CONSTRAINT floor_config_floor_key;
    END IF;

    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conrelid = 'floor_config'::regclass
          AND conname = 'floor_config_wh_floor_key'
    ) THEN
        ALTER TABLE floor_config ADD CONSTRAINT floor_config_wh_floor_key UNIQUE (warehouse_code, floor);
    END IF;
END $$;

-- 5. floor_master: switch unique constraint from (floor) -> (warehouse_code, floor)
ALTER TABLE floor_master ADD COLUMN IF NOT EXISTS warehouse_code TEXT NOT NULL DEFAULT 'MAIN';
CREATE INDEX IF NOT EXISTS idx_floor_master_wh ON floor_master (warehouse_code);

DO $$
BEGIN
    IF EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conrelid = 'floor_master'::regclass
          AND conname = 'floor_master_floor_key'
    ) THEN
        ALTER TABLE floor_master DROP CONSTRAINT floor_master_floor_key;
    END IF;

    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conrelid = 'floor_master'::regclass
          AND conname = 'floor_master_wh_floor_key'
    ) THEN
        ALTER TABLE floor_master ADD CONSTRAINT floor_master_wh_floor_key UNIQUE (warehouse_code, floor);
    END IF;
END $$;

-- 6. binner_workforce: add warehouse_code + index
ALTER TABLE binner_workforce ADD COLUMN IF NOT EXISTS warehouse_code TEXT NOT NULL DEFAULT 'MAIN';
CREATE INDEX IF NOT EXISTS idx_binner_workforce_wh ON binner_workforce (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_binner_workforce_wh_floor ON binner_workforce (warehouse_code, floor);

-- Done! Verify counts per warehouse:
SELECT 'warehouses' AS table_name, code AS warehouse_code, 1 AS row_count FROM warehouses
UNION ALL
SELECT 'raw_data', warehouse_code, COUNT(*) FROM raw_data GROUP BY warehouse_code
UNION ALL
SELECT 'bill_data', warehouse_code, COUNT(*) FROM bill_data GROUP BY warehouse_code
UNION ALL
SELECT 'stock_transfer', warehouse_code, COUNT(*) FROM stock_transfer GROUP BY warehouse_code
UNION ALL
SELECT 'stock_data', warehouse_code, COUNT(*) FROM stock_data GROUP BY warehouse_code
UNION ALL
SELECT 'config', warehouse_code, COUNT(*) FROM config GROUP BY warehouse_code
UNION ALL
SELECT 'floor_config', warehouse_code, COUNT(*) FROM floor_config GROUP BY warehouse_code
UNION ALL
SELECT 'floor_master', warehouse_code, COUNT(*) FROM floor_master GROUP BY warehouse_code
UNION ALL
SELECT 'binner_workforce', warehouse_code, COUNT(*) FROM binner_workforce GROUP BY warehouse_code;
