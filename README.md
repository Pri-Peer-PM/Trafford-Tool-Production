# Trafford Tool Production

A production-ready Flask web application that converts Excel-based rule specifications into executable TRF rule exports using a Rules Hub-inspired interface.

This public production edition uses generic sample data and generic export defaults. Client-specific workbooks and documents are intentionally not included.

## Features

- Upload `.xlsx` rule input files
- Parse rule notes into structured mapping clauses
- Group related outputs into multi-output rules
- Generate executable `EvaluateDMN` rules with FEEL expressions
- Preview generated rules, source rows, and warnings before export
- Download a `.trf` JSON export
- Edit client, site, status, naming prefix, and exported-by metadata
- Download a generic input template from the UI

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

## Input format

The expected Excel columns are:

1. `SECTION`
2. `INPUT FIELD NAMES`
3. `OUTPUT FIELD NAMES`
4. `HUBX FIELD NAME`
5. `SAMPLE VALUES`
6. `RULE NOTES`

Rows containing `no rule required` or `no action required` are skipped. Malformed or incomplete notes are shown as conversion warnings in the UI.

## Production deployment

The app exposes a Flask WSGI `app` in `app.py`, so Vercel can deploy it directly with the Python runtime and route all requests through a production function. No client secrets or environment variables are required.

## Output

The generated `.trf` file is UTF-8 JSON containing:

- top-level export metadata
- client and site display names
- rule shell metadata
- `EvaluateDMN` actions
- `FIRST` hit policy
- executable FEEL conditions and result expressions
- human-readable `ruleTable` row values
