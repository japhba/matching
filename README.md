# Stable Roommates Matching — Google Apps Script

A Google Sheets add-on that solves the **Stable Roommates Problem** using **Irving's algorithm** (1985). Participants submit preferences privately via a Google Form, and the admin gets a stable matching — all inside a Google Sheet.

## Quick Start

1. Create a new Google Sheet
2. Open **Extensions > Apps Script**
3. Copy the `.gs` files into the script editor and replace `appsscript.json` (View > Show manifest file)
4. Reload the spreadsheet
5. Click **Roommate Matching > Load Example Data** to see it in action

## How It Works

```
Admin fills Participants sheet
  → "Generate / Update Form" creates a Google Form with dropdowns
  → Participants submit privately via form URL
  → Matching runs automatically on each submission
  → Admin can also click "Run Matching" manually → Results sheet
```

### Sheets

- **Participants** — list of all participant names (column A)
- **Form Responses** — auto-created, hidden & protected (raw form submissions)
- **Results** — stable matching output with metadata

### Menu Items

| Item | What it does |
|---|---|
| Generate / Update Form | Create (or recreate) a Google Form with preference dropdowns |
| Run Matching | Manually read responses, validate, and compute matching |
| Show Form URL | Display the form's published and edit URLs |
| View Submission Status | Show who has submitted and who hasn't |
| Load Example Data | Populate sheets with 6-person demo data and run matching |

### Privacy

Preferences are submitted through a Google Form — participants never see each other's rankings. The responses sheet is hidden and protected.

### Resubmission

Participants can submit multiple times. Only their latest submission is used.

### Auto-Matching on Submit

An installable trigger runs the matching algorithm automatically each time someone submits the form. Results update in real time.

### Form Regeneration

When the participant list changes, use "Generate / Update Form" to recreate the form. This trashes the old form and deletes old responses (with a confirmation prompt).

## Algorithm

Irving's Stable Roommates algorithm runs in two phases:

1. **Phase 1** — Gale-Shapley-like proposals to reduce preference lists
2. **Phase 2** — Rotation elimination until all lists have exactly one entry

O(n²) time complexity — handles up to ~200 participants comfortably within Apps Script limits.

## Files

| File | Purpose |
|---|---|
| `Code.gs` | Menu, orchestration, example data setup |
| `FormIO.gs` | Form creation, response reading, submission status |
| `Irving.gs` | Pure algorithm implementation (no Sheets API) |
| `Validation.gs` | Input validation (even count, completeness, duplicates) |
| `SheetIO.gs` | Batch read/write to Google Sheets |
| `TestIrving.gs` | Unit tests with known examples and stability verifier |
| `appsscript.json` | Apps Script manifest (V8 runtime, OAuth scopes) |
