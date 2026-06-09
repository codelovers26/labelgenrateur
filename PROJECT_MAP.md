# Ettiquette ZAMZAM v6 — Project Map

**Zamzam Mall Label Generator** (v6.0.0)
Desktop automation: ingest product lists (PDF/CSV/Excel), generate barcodes, fill Illustrator ticket templates, produce print-ready montage sheets.

---

## What changed from v5 → v6 (all bugs fixed)

| # | Bug | Fix |
|---|-----|-----|
| 1 | `doc.saveAs()` overwrote master template on first product | Updater now reopens the original template after each `saveAs` from `templatePath` |
| 2 | Wait loop used `total_qty` but updater writes one `.ai` per unique ref | `expected_ai = len(products)` — unique count only |
| 3 | `_setup_drag_drop()` called twice → every drop registered twice | Called once in `__init__` only, removed from `build_ui` |
| 4 | `log()` called `self.root.update()` from worker thread (Tkinter crash) | All UI updates go through `status_queue`, `log()` uses `Text` widget |
| 5 | Bare `except: pass` silently swallowed COM errors | All except blocks log to `logger.error(...)` |
| 6 | Settings saved `csv_path` into `images_folder` | Separate entry fields for each path |
| 7 | Progress bar switched to indeterminate immediately, hiding real % | Stays `determinate` throughout; queue drives value 0→100 |
| 8 | Window `resizable(False,False)` cut off on HiDPI/small screens | `resizable(True,True)` with `minsize(640,700)` + DPI awareness |
| 9 | JSX `getConfigValue()` regex broke on `null` values | `eval("(" + configRaw + ")")` — handles null/bool/array |
| 10 | Outlines layer never cleared — doubled on retry runs | Layer contents cleared before redraw |
| 11 | Placed cards used linked files — broken after folder move | `placed.embed()` called after each placement |
| 12 | Artboard sort used 10pt threshold — wrong on small pages | Threshold = `PAGE_H * 0.5` |
| 13 | `validate_template` loaded entire `.ai` into RAM | Chunked binary search (64 KB chunks) |
| 14 | Barcode generation was sequential | `ThreadPoolExecutor(max_workers=6)` parallel generation |
| 15 | Existing barcodes regenerated on retry | Skip if file already exists |
| 16 | PDF montage used default `PDFSaveOptions` | `PDFPreset = "[Press Quality]"` |
| 17 | No cancel button | `threading.Event` cancel token + CANCEL button during run |
| 18 | Status log was a single overwriting label | Scrollable `tk.Text` widget with colour tags |
| 19 | File listbox had no scrollbar, capped at 4 rows | Scrollbar attached, height=5 |
| 20 | Preview blocked UI with `messagebox` | Results shown inline in the log panel |
| 21 | Barcode index mismatch: `i+2` in CSV vs `i+1` in names | Both now use `i+1` (0001-based) |
| 22 | PDF opened 4× (1 table + 3 regex passes) | Single open, cached per page |

---

## File layout

```
ZamzamV6/
├── main.py                  # Application — all fixes applied
├── config.json              # Runtime bridge (written per job)
├── run.bat                  # Windows launcher
├── PROJECT_MAP.md           # This file
├── updater_generic.jsx      # Fixed: reopens template per product, eval() parser
├── montage_generic.jsx      # Fixed: clear outlines, embed placed, eval() parser
├── logs/
│   └── app.log
└── *.ai  (ticket templates — place alongside these files)
```

## How to run
1. Copy all files into one folder alongside the `.ai` ticket templates.
2. Double-click **`run.bat`** or `python main.py`.
3. Add PDF/CSV/Excel files, pick a design, click **RUN AUTOMATION** (or press **F9**).

## Keyboard shortcuts
| Key | Action |
|-----|--------|
| Ctrl+O | Add files |
| F5 | Preview |
| F9 | Run automation |
| Ctrl+P | Print final |
