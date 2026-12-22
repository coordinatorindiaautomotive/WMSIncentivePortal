# India Automotives — Warehouse Incentive Tracker

Production-ready Warehouse Incentive Tracker backed by **Supabase (PostgreSQL)** with two frontends sharing the exact same Python calculation engine (`engine.py`), database layer (`db.py`), and styled Excel exporter (`export_excel.py`):

- **Pro Enterprise Web Portal (`server.py` + `static/index.html`)** — FastAPI + pixel-perfect executive UI (`run_portal.bat`)
- **Streamlit Dashboard (`app.py`)** — Streamlit web app (`run_app.bat`)

## Tech Stack
- **Backend / Engine:** Python 3.11+, FastAPI, Uvicorn, Pandas, NumPy, OpenPyXL, Xlrd, Supabase Python SDK
- **Frontend (Pro UI):** Responsive HTML/CSS/JS + Chart.js + SweetAlert2
- **Frontend (Streamlit):** Streamlit + Plotly
- **Database:** Supabase (PostgreSQL) — 8 tables (`raw_data`, `bill_data`, `stock_transfer`, `stock_data`, `config`, `floor_config`, `floor_master`, `binner_workforce`)

## Quick Start

1. **Create Supabase Tables**
   - Open your Supabase SQL Editor and execute [`schema.sql`](schema.sql).

2. **Configure Environment**
   - Copy `.env.example` to `.env` and fill in your credentials:
     ```env
     SUPABASE_URL=https://your-project-ref.supabase.co
     SUPABASE_KEY=your-supabase-service-role-or-anon-key
     ```
   - *(Also supports `NEXT_PUBLIC_SUPABASE_URL` and `NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY`.)*

3. **Run the Portal**
   - **Pro FastAPI UI (Recommended):** Double-click **`run_portal.bat`** (opens `http://127.0.0.1:8000`).
   - **Streamlit UI:** Double-click **`run_app.bat`**.

## Key Features
- **Exact Rule Parity** with Google Apps Script (Pickers, Checkers, Helpers, Binners equal floor-wise split, optional monthly gate, near-miss coaching list)
- **Parallel Supabase Loading & Smart Caching** (`30-min` facts cache, `15-sec` master cache, column projection)
- **Unmapped Parts & Prefix Fixer** (1-click prefix mapping, inline bin editor, Excel export & bulk upload fix)
- **Styled 9-Sheet Excel Export** (`openpyxl` with navy/blue/red banners, `₹#,##0` Indian currency format, `SUBTOTAL(109,...)` totals, auto-filter & frozen headers)
- **Employee 360° Scorecard** with WhatsApp-ready slip copy & **Policy What-If Impact Preview**
- **Chunked Bulk Uploads** (`.csv`, `.xls`, `.xlsx`, 2,000 rows/batch)
- **Admin Console** (`Floor Master`, `Floor Share %`, `Binner Workforce Assignment`)

## Security Note
Never commit `.env` or `.streamlit/secrets.toml` to GitHub — both are excluded by `.gitignore`.
