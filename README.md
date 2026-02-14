# Stable Roommates Matching — Google Apps Script

A Google Sheets add-on that solves the **Stable Roommates Problem** using **Irving's algorithm** (1985). Enter participant preferences as ranked lists, and get a stable matching — all inside a Google Sheet.

## Quick Start

1. Create a new Google Sheet
2. Open **Extensions > Apps Script**
3. Copy the `.gs` files into the script editor and replace `appsscript.json` (View > Show manifest file)
4. Reload the spreadsheet
5. Click **Roommate Matching > Load Example Data** to see it in action

## How It Works

- **Participants** sheet — list of all participant names
- **Preferences** sheet — each person ranks all others via dropdowns (green = most preferred)
- **Results** sheet — stable matching output with metadata

The matching auto-updates when you edit the Preferences sheet, or run manually via the menu.

## Algorithm

Irving's Stable Roommates algorithm runs in two phases:

1. **Phase 1** — Gale-Shapley-like proposals to reduce preference lists
2. **Phase 2** — Rotation elimination until all lists have exactly one entry

O(n²) time complexity — handles up to ~200 participants comfortably within Apps Script limits.

## Files

| File | Purpose |
|---|---|
| `Code.gs` | Menu, triggers, orchestration, example data setup |
| `Irving.gs` | Pure algorithm implementation (no Sheets API) |
| `Validation.gs` | Input validation (even count, completeness, duplicates) |
| `SheetIO.gs` | Batch read/write to Google Sheets |
| `TestIrving.gs` | Unit tests with known examples and stability verifier |
| `appsscript.json` | Apps Script manifest (V8 runtime) |
