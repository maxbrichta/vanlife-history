# Vanlife History

A socio-technical history of van life, built as an 8-bit horizontal drive over a
long-form archive. Each stop on the road is a year; each year carries a Physical,
Digital and Cultural layer, a full entry, and its sources.

## Updating the content

The spreadsheet is the source of truth for everything you'd want to edit.

1. Edit `source/van-life-timeline-source.xlsx`.
2. Commit and push it.
3. The Action rebuilds `site/years.json` and `site/labels.json`, commits them, and
   deploys the site.

Nothing else is needed. To rebuild locally instead:

    cd site
    pip install openpyxl
    python3 ../tools/sync_from_workbook.py ../source/van-life-timeline-source.xlsx

The workbook's first tab documents the cell conventions: one bullet per line,
paragraphs separated by a blank line, sources written as `Label :: URL`.

## Layout

    site/      what gets served: index.html, years.json, labels.json
    source/    the workbook — edit this
    tools/     the converters the Action runs
    .github/   the build and deploy workflow

## What the workbook does not carry

Three things live in `site/years.json` only, and are merged back in on every
rebuild rather than overwritten:

- **Archive rows.** The "IN THE ARCHIVE" blog and forum lists with their Wayback
  capture counts. Too nested for a grid.
- **Props beyond the vehicle.** 1995 carries a second figure alongside its box van.
- **Billboard offsets and prop positions.** Structural, not editable text.

A year present in `years.json` but absent from the sheet is **kept**, not deleted,
and reported in the build log. Removing a stop is deliberate: run the sync locally
with `--delete-missing`.

## First-time setup

1. Push this repo to GitHub as `Vanlife-History`.
2. Settings → Actions → General → Workflow permissions: **Read and write**, so the
   Action can commit the rebuilt JSON.
3. Push any change to `main`. The `data` job rebuilds and commits the JSON.

The `deploy` job stays switched off until you ask for it, because GitHub Pages
cannot be configured on a private repo on the free plan and its setup step
hard-fails when Pages is off. When you are ready to serve the site:

1. Make the repo public, or move to a plan that serves Pages from private repos.
2. Settings → Pages → Source: **GitHub Actions**.
3. Settings → Secrets and variables → Actions → Variables → New variable:
   `DEPLOY_PAGES` = `true`.

## Editing the site itself

`site/index.html` is one self-contained file: canvas, styles and script. The data
it reads is fetched at load from `years.json` and `labels.json` beside it, so the
site works from any static host and has no runtime dependencies.

Append `?edit` to the URL, or press Ctrl+Alt+E (Control+Option+E on a Mac), to open
the in-page editor. It previews changes only — nothing it does is saved. The
workbook is where edits persist.
