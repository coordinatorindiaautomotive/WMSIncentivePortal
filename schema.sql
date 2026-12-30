-- =============================================================================
-- India Automotives Multi-Warehouse Incentive Tracker
-- Supabase (PostgreSQL) Schema + Default Seed Data (Fresh Install)
-- For existing single-warehouse databases, run migrate_multi_warehouse.sql instead.
-- =============================================================================

-- 0. warehouses: Master Registry of Warehouses
CREATE TABLE IF NOT EXISTS warehouses (
    id          BIGSERIAL PRIMARY KEY,
    code        TEXT UNIQUE NOT NULL,
    name        TEXT UNIQUE NOT NULL,
    location    TEXT DEFAULT '',
    is_active   BOOLEAN NOT NULL DEFAULT TRUE,
    notes       TEXT DEFAULT '',
    created_at  TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

INSERT INTO warehouses (code, name, location, is_active, notes)
VALUES ('MAIN', 'Main Warehouse', '', TRUE, 'Default warehouse')
ON CONFLICT (code) DO NOTHING;

-- 1. raw_data: WMS Lifecycle Report (Single Source of Truth for Pick/Billed Qty)
CREATE TABLE IF NOT EXISTS raw_data (
    id                      BIGSERIAL PRIMARY KEY,
    warehouse_code          TEXT NOT NULL DEFAULT 'MAIN',
    date                    TEXT,
    ticket_no               TEXT,
    ticket_entry_time       TEXT,
    order_no                TEXT,
    party_code              TEXT,
    party_name              TEXT,
    route                   TEXT,
    salesman                TEXT,
    pick_qty                NUMERIC DEFAULT 0,
    priority                TEXT,
    picker_name             TEXT,
    picker_code             TEXT,
    picker_assigned_at      TEXT,
    picking_status          TEXT,
    bill_no                 TEXT,
    billing_time            TEXT,
    billed_qty              NUMERIC DEFAULT 0,
    invoice_amount          NUMERIC DEFAULT 0,
    checking_start_time     TEXT,
    checking_end_time       TEXT,
    checking_duration       TEXT,
    short_qty               NUMERIC DEFAULT 0,
    excess_qty              NUMERIC DEFAULT 0,
    damage_qty              NUMERIC DEFAULT 0,
    checker_name            TEXT,
    helper_name             TEXT,
    binner_name             TEXT,
    floor                   TEXT,
    billing_remarks         TEXT,
    dispatch_no             TEXT,
    dispatch_time           TEXT,
    driver_name             TEXT,
    driver_mobile           TEXT,
    vehicle_number          TEXT,
    dispatch_status         TEXT,
    total_turnaround_sla    TEXT
);

CREATE INDEX IF NOT EXISTS idx_raw_data_ticket_no         ON raw_data (ticket_no);
CREATE INDEX IF NOT EXISTS idx_raw_data_ticket_entry_time ON raw_data (ticket_entry_time);
CREATE INDEX IF NOT EXISTS idx_raw_data_bill_no           ON raw_data (bill_no);
CREATE INDEX IF NOT EXISTS idx_raw_data_wh                ON raw_data (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_raw_data_wh_bill           ON raw_data (warehouse_code, bill_no);
CREATE INDEX IF NOT EXISTS idx_raw_data_wh_tkt            ON raw_data (warehouse_code, ticket_no);

-- 2. bill_data: Billing Detail Report
CREATE TABLE IF NOT EXISTS bill_data (
    id              BIGSERIAL PRIMARY KEY,
    warehouse_code  TEXT NOT NULL DEFAULT 'MAIN',
    doc_no          TEXT,
    part_no         TEXT,
    bill_qty        NUMERIC DEFAULT 0
);

CREATE INDEX IF NOT EXISTS idx_bill_data_doc_no  ON bill_data (doc_no);
CREATE INDEX IF NOT EXISTS idx_bill_data_part_no ON bill_data (part_no);
CREATE INDEX IF NOT EXISTS idx_bill_data_wh      ON bill_data (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_bill_data_wh_doc  ON bill_data (warehouse_code, doc_no);

-- 3. stock_transfer: Stock Transfer Report
CREATE TABLE IF NOT EXISTS stock_transfer (
    id              BIGSERIAL PRIMARY KEY,
    warehouse_code  TEXT NOT NULL DEFAULT 'MAIN',
    doc_no          TEXT,
    part_no         TEXT,
    bill_qty        NUMERIC DEFAULT 0
);

CREATE INDEX IF NOT EXISTS idx_stock_transfer_doc_no  ON stock_transfer (doc_no);
CREATE INDEX IF NOT EXISTS idx_stock_transfer_part_no ON stock_transfer (part_no);
CREATE INDEX IF NOT EXISTS idx_stock_trf_wh           ON stock_transfer (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_stock_trf_wh_doc       ON stock_transfer (warehouse_code, doc_no);

-- 4. stock_data: Stock / Bin Master
CREATE TABLE IF NOT EXISTS stock_data (
    id              BIGSERIAL PRIMARY KEY,
    warehouse_code  TEXT NOT NULL DEFAULT 'MAIN',
    part_num        TEXT,
    root_part_num   TEXT,
    bin_location    TEXT
);

CREATE INDEX IF NOT EXISTS idx_stock_data_part_num      ON stock_data (part_num);
CREATE INDEX IF NOT EXISTS idx_stock_data_root_part_num ON stock_data (root_part_num);
CREATE INDEX IF NOT EXISTS idx_stock_data_wh            ON stock_data (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_stock_data_wh_pt         ON stock_data (warehouse_code, part_num);

-- 5. config: Per-Warehouse Policy & Rule Configuration
CREATE TABLE IF NOT EXISTS config (
    warehouse_code  TEXT NOT NULL DEFAULT 'MAIN',
    parameter       TEXT NOT NULL,
    value           TEXT DEFAULT '',
    description     TEXT DEFAULT '',
    PRIMARY KEY (warehouse_code, parameter)
);

INSERT INTO config (warehouse_code, parameter, value, description) VALUES
    ('MAIN', 'PICKER_MIN_QTY',          '200',  'Minimum daily billed quantity for Picker eligibility'),
    ('MAIN', 'PICKER_MIN_RATIO',        '0.85', 'Minimum daily Fill Rate (Billed / Pick) ratio for Picker & Floor eligibility'),
    ('MAIN', 'PICKER_RATE',             '0.15', 'Incentive rate per billed unit for Pickers (INR)'),
    ('MAIN', 'POOL_RATE',               '0.12', 'Combined Checker + Helper pool rate per billed unit (INR)'),
    ('MAIN', 'CHECKER_SHARE',           '0.55', 'Checker share of POOL_RATE'),
    ('MAIN', 'HELPER_SHARE',            '0.45', 'Helper share of POOL_RATE'),
    ('MAIN', 'CHECKER_HELPER_MIN_QTY',  '250',  'Minimum daily billed quantity for Checker & Helper eligibility'),
    ('MAIN', 'BINNER_RATE',             '0.10', 'Base Binner rate per unit (legacy / reference INR)'),
    ('MAIN', 'BINNER_MIN_QTY',          '200',  'Minimum daily billed quantity for Binner eligibility (legacy / reference)'),
    ('MAIN', 'DATE_BASIS',              'Ticket Entry', 'Working date basis: Ticket Entry or Billing'),
    ('MAIN', 'MONTHLY_GATE',            'false', 'Enable Picker monthly minimum billed qty gate (true/false)'),
    ('MAIN', 'PICKER_MONTHLY_MIN',      '7000', 'Minimum monthly billed quantity for Pickers when MONTHLY_GATE is true'),
    ('MAIN', 'EXCLUDE_NAMES',           '—, -, N/A, NA, NONE', 'Comma-separated placeholder names to ignore'),
    ('MAIN', 'COUNT_CANCELLED_IN_PICK', 'true', 'Include Cancelled/Assigned status rows in Pick Qty (true/false)'),
    ('MAIN', 'REMOVE_DUPLICATE_TICKETS','true', 'Deduplicate WMS rows by TICKET NO keeping last row (true/false)'),
    ('MAIN', 'FROM_DATE',               '',     'Optional default start date filter (YYYY-MM-DD)'),
    ('MAIN', 'TO_DATE',                 '',     'Optional default end date filter (YYYY-MM-DD)'),
    ('MAIN', 'FLOOR_RATE',              '0.25', 'Default floor-wise binner pool rate per billed unit (INR)'),
    ('MAIN', 'FLOOR_MIN_BASIS',         'Per Day', 'Basis for floor minimum quantity check'),
    ('MAIN', 'FLOOR_PREFIX_MAP',        'B=Basement, G=Ground Floor, F=First Floor, S=Second Floor', 'Bin prefix to floor mapping (auto-synced from floor_master)')
ON CONFLICT (warehouse_code, parameter) DO NOTHING;

-- 6. floor_config: Per-Warehouse Floor-Wise Rate, Min Qty & Share %
CREATE TABLE IF NOT EXISTS floor_config (
    id              BIGSERIAL PRIMARY KEY,
    warehouse_code  TEXT NOT NULL DEFAULT 'MAIN',
    floor           TEXT NOT NULL,
    rate            NUMERIC NOT NULL DEFAULT 0.25,
    min_qty         NUMERIC NOT NULL DEFAULT 0,
    share_pct       NUMERIC NOT NULL DEFAULT 0,
    notes           TEXT DEFAULT '',
    CONSTRAINT floor_config_wh_floor_key UNIQUE (warehouse_code, floor)
);

CREATE INDEX IF NOT EXISTS idx_floor_config_wh ON floor_config (warehouse_code);

INSERT INTO floor_config (warehouse_code, floor, rate, min_qty, share_pct, notes) VALUES
    ('MAIN', 'Basement',     0.25, 0, 35, 'Default seed configuration'),
    ('MAIN', 'Ground Floor', 0.25, 0, 10, 'Default seed configuration'),
    ('MAIN', 'First Floor',  0.25, 0, 45, 'Default seed configuration'),
    ('MAIN', 'Second Floor', 0.25, 0, 10, 'Default seed configuration')
ON CONFLICT (warehouse_code, floor) DO NOTHING;

-- 7. floor_master: Per-Warehouse Floor Name to Bin Prefix Master
CREATE TABLE IF NOT EXISTS floor_master (
    id              BIGSERIAL PRIMARY KEY,
    warehouse_code  TEXT NOT NULL DEFAULT 'MAIN',
    floor           TEXT NOT NULL,
    prefix          TEXT NOT NULL,
    notes           TEXT DEFAULT '',
    CONSTRAINT floor_master_wh_floor_key UNIQUE (warehouse_code, floor)
);

CREATE INDEX IF NOT EXISTS idx_floor_master_wh ON floor_master (warehouse_code);

INSERT INTO floor_master (warehouse_code, floor, prefix, notes) VALUES
    ('MAIN', 'Basement',     'B', 'Bin locations starting with B'),
    ('MAIN', 'Ground Floor', 'G', 'Bin locations starting with G'),
    ('MAIN', 'First Floor',  'F', 'Bin locations starting with F'),
    ('MAIN', 'Second Floor', 'S', 'Bin locations starting with S')
ON CONFLICT (warehouse_code, floor) DO NOTHING;

-- 8. binner_workforce: Per-Warehouse Binner Assignment per Floor
CREATE TABLE IF NOT EXISTS binner_workforce (
    id              BIGSERIAL PRIMARY KEY,
    warehouse_code  TEXT NOT NULL DEFAULT 'MAIN',
    floor           TEXT NOT NULL,
    binner_name     TEXT NOT NULL,
    notes           TEXT DEFAULT ''
);

CREATE INDEX IF NOT EXISTS idx_binner_workforce_floor    ON binner_workforce (floor);
CREATE INDEX IF NOT EXISTS idx_binner_workforce_wh       ON binner_workforce (warehouse_code);
CREATE INDEX IF NOT EXISTS idx_binner_workforce_wh_floor ON binner_workforce (warehouse_code, floor);

-- 9. portal_cache: Pre-computed gzipped JSON snapshot per warehouse (~200ms cold starts!)
CREATE TABLE IF NOT EXISTS portal_cache (
    warehouse_code  TEXT PRIMARY KEY,
    payload_gz_b64  TEXT NOT NULL,
    updated_at      TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
