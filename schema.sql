-- =============================================================================
-- India Automotives Warehouse Incentive Tracker
-- Supabase (PostgreSQL) Schema + Default Seed Data
-- Run this script once in the Supabase SQL Editor.
-- =============================================================================

-- 1. raw_data: WMS Lifecycle Report (Single Source of Truth for Pick/Billed Qty)
CREATE TABLE IF NOT EXISTS raw_data (
    id                      BIGSERIAL PRIMARY KEY,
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

-- 2. bill_data: Billing Detail Report
CREATE TABLE IF NOT EXISTS bill_data (
    id          BIGSERIAL PRIMARY KEY,
    doc_no      TEXT,
    part_no     TEXT,
    bill_qty    NUMERIC DEFAULT 0
);

CREATE INDEX IF NOT EXISTS idx_bill_data_doc_no  ON bill_data (doc_no);
CREATE INDEX IF NOT EXISTS idx_bill_data_part_no ON bill_data (part_no);

-- 3. stock_transfer: Stock Transfer Report
CREATE TABLE IF NOT EXISTS stock_transfer (
    id          BIGSERIAL PRIMARY KEY,
    doc_no      TEXT,
    part_no     TEXT,
    bill_qty    NUMERIC DEFAULT 0
);

CREATE INDEX IF NOT EXISTS idx_stock_transfer_doc_no  ON stock_transfer (doc_no);
CREATE INDEX IF NOT EXISTS idx_stock_transfer_part_no ON stock_transfer (part_no);

-- 4. stock_data: Stock / Bin Master
CREATE TABLE IF NOT EXISTS stock_data (
    id              BIGSERIAL PRIMARY KEY,
    part_num        TEXT,
    root_part_num   TEXT,
    bin_location    TEXT
);

CREATE INDEX IF NOT EXISTS idx_stock_data_part_num      ON stock_data (part_num);
CREATE INDEX IF NOT EXISTS idx_stock_data_root_part_num ON stock_data (root_part_num);

-- 5. config: Global Policy & Rule Configuration
CREATE TABLE IF NOT EXISTS config (
    parameter   TEXT PRIMARY KEY,
    value       TEXT DEFAULT '',
    description TEXT DEFAULT ''
);

INSERT INTO config (parameter, value, description) VALUES
    ('PICKER_MIN_QTY',          '200',  'Minimum daily billed quantity for Picker eligibility'),
    ('PICKER_MIN_RATIO',        '0.85', 'Minimum daily Fill Rate (Billed / Pick) ratio for Picker & Warehouse eligibility'),
    ('PICKER_RATE',             '0.15', 'Incentive rate per billed unit for Pickers (INR)'),
    ('POOL_RATE',               '0.12', 'Combined Checker + Helper pool rate per billed unit (INR)'),
    ('CHECKER_SHARE',           '0.55', 'Checker share of POOL_RATE'),
    ('HELPER_SHARE',            '0.45', 'Helper share of POOL_RATE'),
    ('CHECKER_HELPER_MIN_QTY',  '250',  'Minimum daily billed quantity for Checker & Helper eligibility'),
    ('BINNER_RATE',             '0.10', 'Base Binner rate per unit (legacy / reference INR)'),
    ('BINNER_MIN_QTY',          '200',  'Minimum daily billed quantity for Binner eligibility (legacy / reference)'),
    ('DATE_BASIS',              'Ticket Entry', 'Working date basis: Ticket Entry or Billing'),
    ('MONTHLY_GATE',            'false', 'Enable Picker monthly minimum billed qty gate (true/false)'),
    ('PICKER_MONTHLY_MIN',      '7000', 'Minimum monthly billed quantity for Pickers when MONTHLY_GATE is true'),
    ('EXCLUDE_NAMES',           '—, -, N/A, NA, NONE', 'Comma-separated placeholder names to ignore'),
    ('COUNT_CANCELLED_IN_PICK', 'true', 'Include Cancelled/Assigned status rows in Pick Qty (true/false)'),
    ('REMOVE_DUPLICATE_TICKETS','true', 'Deduplicate WMS rows by TICKET NO keeping last row (true/false)'),
    ('FROM_DATE',               '',     'Optional default start date filter (YYYY-MM-DD)'),
    ('TO_DATE',                 '',     'Optional default end date filter (YYYY-MM-DD)'),
    ('FLOOR_RATE',              '0.25', 'Default floor-wise binner pool rate per billed unit (INR)'),
    ('FLOOR_MIN_BASIS',         'Per Day', 'Basis for floor minimum quantity check'),
    ('FLOOR_PREFIX_MAP',        'B=Basement, G=Ground Floor, F=First Floor, S=Second Floor', 'Bin prefix to floor mapping (auto-synced from floor_master)')
ON CONFLICT (parameter) DO NOTHING;

-- 6. floor_config: Floor-Wise Rate, Min Qty & Share %
CREATE TABLE IF NOT EXISTS floor_config (
    id          BIGSERIAL PRIMARY KEY,
    floor       TEXT UNIQUE NOT NULL,
    rate        NUMERIC NOT NULL DEFAULT 0.25,
    min_qty     NUMERIC NOT NULL DEFAULT 0,
    share_pct   NUMERIC NOT NULL DEFAULT 0,
    notes       TEXT DEFAULT ''
);

INSERT INTO floor_config (floor, rate, min_qty, share_pct, notes) VALUES
    ('Basement',     0.25, 0, 35, 'Default seed configuration'),
    ('Ground Floor', 0.25, 0, 10, 'Default seed configuration'),
    ('First Floor',  0.25, 0, 45, 'Default seed configuration'),
    ('Second Floor', 0.25, 0, 10, 'Default seed configuration')
ON CONFLICT (floor) DO NOTHING;

-- 7. floor_master: Floor Name to Bin Prefix Master
CREATE TABLE IF NOT EXISTS floor_master (
    id      BIGSERIAL PRIMARY KEY,
    floor   TEXT UNIQUE NOT NULL,
    prefix  TEXT NOT NULL,
    notes   TEXT DEFAULT ''
);

INSERT INTO floor_master (floor, prefix, notes) VALUES
    ('Basement',     'B', 'Bin locations starting with B'),
    ('Ground Floor', 'G', 'Bin locations starting with G'),
    ('First Floor',  'F', 'Bin locations starting with F'),
    ('Second Floor', 'S', 'Bin locations starting with S')
ON CONFLICT (floor) DO NOTHING;

-- 8. binner_workforce: Binner Assignment per Floor
CREATE TABLE IF NOT EXISTS binner_workforce (
    id          BIGSERIAL PRIMARY KEY,
    floor       TEXT NOT NULL,
    binner_name TEXT NOT NULL,
    notes       TEXT DEFAULT ''
);

CREATE INDEX IF NOT EXISTS idx_binner_workforce_floor ON binner_workforce (floor);

INSERT INTO binner_workforce (floor, binner_name, notes)
SELECT v.floor, v.binner_name, v.notes
FROM (VALUES
    ('First Floor',  'Sunil Kumar',         ''),
    ('Basement',     'Girraj Prasad Meena', ''),
    ('First Floor',  'Pawan Goswami',       ''),
    ('Ground Floor', 'Sunil',               ''),
    ('Second Floor', 'ANKIT SHARMA',        ''),
    ('Basement',     'Shubham Tanwar',      ''),
    ('Second Floor', 'DEEPAK BAIRWA',       ''),
    ('Ground Floor', 'Kamal Kumar Saini',   ''),
    ('Basement',     'Gaurav Kumar Beragi', ''),
    ('First Floor',  'Dilkush Ram',         ''),
    ('Ground Floor', 'Vinit Singh',         ''),
    ('First Floor',  'Om Prakash Meena',    ''),
    ('Basement',     'Kuldeep Jangid',      ''),
    ('First Floor',  'Neha Morya',          ''),
    ('First Floor',  'Priya Sharma',        ''),
    ('First Floor',  'Ashok Kumar Sharma',  '')
) AS v(floor, binner_name, notes)
WHERE NOT EXISTS (
    SELECT 1 FROM binner_workforce bw
    WHERE LOWER(TRIM(bw.floor)) = LOWER(TRIM(v.floor))
      AND LOWER(TRIM(bw.binner_name)) = LOWER(TRIM(v.binner_name))
);

-- =============================================================================
-- Note on Row Level Security (RLS):
-- If using the Supabase `service_role` key in .env (recommended for internal
-- server-side Streamlit apps), RLS is bypassed automatically.
-- If you connect with an `anon` key instead, uncomment the policies below:
--
-- ALTER TABLE raw_data         ENABLE ROW LEVEL SECURITY;
-- ALTER TABLE bill_data        ENABLE ROW LEVEL SECURITY;
-- ALTER TABLE stock_transfer   ENABLE ROW LEVEL SECURITY;
-- ALTER TABLE stock_data       ENABLE ROW LEVEL SECURITY;
-- ALTER TABLE config           ENABLE ROW LEVEL SECURITY;
-- ALTER TABLE floor_config     ENABLE ROW LEVEL SECURITY;
-- ALTER TABLE floor_master     ENABLE ROW LEVEL SECURITY;
-- ALTER TABLE binner_workforce ENABLE ROW LEVEL SECURITY;
-- (Add your appropriate CREATE POLICY rules for authenticated/internal access.)
-- =============================================================================
