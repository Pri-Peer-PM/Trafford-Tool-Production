# Trafford Tool Production

A production-ready Flask web application that converts Excel-based rule specifications into executable TRF rule exports using a Rules Hub-inspired interface.

This public production edition uses generic sample data and generic export defaults. Client-specific workbooks and documents are intentionally not included.

## Features

- Upload `.xlsx` rule input files
- Parse rule notes into structured mapping clauses
- Group related outputs into multi-output rules
- Convert color mapping workbooks into Color01-Color10 rule exports
- Convert SAP task mapping workbooks into SAP task/billable rule exports
- Generate executable `EvaluateDMN` rules with FEEL expressions
- Preview generated rules, source rows, and warnings before export
- Download a `.trf` JSON export
- Follow the visual three-step workflow: Input Template, Input File, Generate & Download
- Edit client, site, status, naming prefix, and exported-by metadata
- Import client and site configuration values from an existing `.trf`/JSON export
- Download generic input templates from the UI
- Use Settings from the right side of the header to manage export configuration and approved users

## Run locally

```bash
./run.sh
```

Then open:

```text
http://127.0.0.1:5001
```

## Manual setup

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python app.py
```

## Run tests

```bash
.venv/bin/python -m unittest -v test_converter.py
```

## Input formats

### Rules Hub Tools

The expected Excel columns are:

1. `SECTION`
2. `INPUT FIELD NAMES`
3. `OUTPUT FIELD NAMES`
4. `HUBX FIELD NAME`
5. `SAMPLE VALUES`
6. `RULE NOTES`

Rows containing `no rule required` or `no action required` are skipped. Malformed or incomplete notes are shown as conversion warnings in the UI.

### Color Tools

Use the generic `COLOR-input-template.xlsx` layout. The converter expands the template into consistent Color01 through Color10 `EvaluateDMN` rules.

### SAP Task Tools

Use the generic `SAP-Tasks-input-template.xlsx` layout. The converter expands empty, blank, whitespace, existing-value, and catch-all Site ID states into one SAP Tasks/Billables rule.

## Production deployment

The app exposes a Flask WSGI `app` in `app.py`, so Vercel can deploy it directly with the Python runtime and route all requests through a production function. The conversion feature requires no secrets. Supabase environment variables are required only when using Save Configuration.


## Supabase configuration saving

The Export Configuration panel includes a Save Configuration button. Each click appends a new history row to Supabase; existing rows are not overwritten. Saves are tagged as `development`, `preview`, or `production` using `APP_ENV`/`VERCEL_ENV`, with local use defaulting to `development`. The browser restores the last imported or saved configuration on refresh; Supabase currently stores append-only history and does not provide cross-device read-back.

1. Open the Supabase SQL editor for your project.
2. Run the files in `supabase/migrations/` in numeric order.
3. Configure these server-side environment variables:
   - `SUPABASE_URL`
   - `SUPABASE_PUBLISHABLE_KEY` (recommended) or `SUPABASE_ANON_KEY`
   - `SUPABASE_TABLE` (optional; defaults to `export_configurations`)
   - `APP_ENV` (optional locally; defaults to `development`)

For local use, copy `.env.example` to `.env` and fill in the Supabase values. `.env` is gitignored. Keep any service-role key server-side only; it must never be placed in browser JavaScript or committed to either repository.

## Output

The generated `.trf` file is UTF-8 JSON containing:

- top-level export metadata
- client and site display names
- rule shell metadata
- `EvaluateDMN` actions
- `FIRST` hit policy
- executable FEEL conditions and result expressions
- human-readable `ruleTable` row values
