# Timeline toolchain

Three files drive the site: `index.html`, `years.json`, `labels.json`.
The workbook is the authoring surface; the JSON is what ships.

    # workbook -> site data
    python3 sync_from_workbook.py van-life-timeline-source.xlsx

    # site data -> workbook (after editing JSON directly, or to regenerate)
    python3 build_workbook.py

Both expect `years.json` and `labels.json` in the working directory.

`sync_from_workbook.py` merges rather than replaces. A year present in
`years.json` but absent from the sheet is kept and reported; pass
`--delete-missing` to actually remove it. Archive rows and props beyond the
vehicle are preserved from the existing JSON either way.

Requires `openpyxl`.
