-- =============================================================================
-- OPTIONAL TURBO BOOST: Pre-computed Snapshot Cache (~200ms cold starts!)
-- Run this once in Supabase SQL Editor.
-- Works automatically on BOTH Render & Vercel serverless with zero downtime.
-- =============================================================================

CREATE TABLE IF NOT EXISTS portal_cache (
    warehouse_code  TEXT PRIMARY KEY,
    payload_gz_b64  TEXT NOT NULL,
    updated_at      TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
