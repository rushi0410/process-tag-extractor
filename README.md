# Process Tag Extractor

Pull the time-series data of specific **process tags** (DCS / historian tags such as `11FC001.PV`) out of very large Excel
workbooks and get it back as one clean, ready-to-use workbook: one column per tag, one row per timestamp.

It is a small local web app. A Python helper reads the workbook as a **stream**, so multi-gigabyte `.xlsx` files do not need to fit in RAM,
and a browser page is the user interface. **It runs entirely on your computer; your data never leaves it.**

![Tag Extractor: step 1, searching a tag list in a workbook](docs/screenshot.png)

## Features

- **Search** a tag list (an Excel file with one tag per row) in every sheet of a big workbook, and see which tags were found, in which sheets, with their description and unit.
- **Base tags**: write just `11FC001` and its siblings `11FC001.PV`, `.SV`, `.MV` and `.MODE` are searched. A name that already ends in one of those is searched as typed.
- **Merge workbooks**: search and join a tag's data across several workbooks (for example one per month).
- **Choose tags**: extract all found tags, or only some, by exact name or partial name (`FC.PV` picks every tag containing those characters in that order). Remove / Restore individual tags.
- **Extract** to a single Excel workbook: timestamps in column A, rows 1 to 3 = tag name / description / unit, data from row 4. Optionally only a time range, and optionally keep timestamps where every selected tag is empty.
- **Repeated timestamps** (for example from overlapping workbooks) are never lost: the first reading stays in `Tag data`, later ones go to `Dup 2 - <tag>`, `Dup 3 - <tag>`, … sheets that say which source sheet each reading came from.
- **Numbers stored as text** (`"12.5"`, `"1,234.5"`, `"1e3"`, `"1,23,456"`) become real numbers; anything that cannot be a number (`Bad`, `AUTO`) is kept as text and reported.
- **Live view** with progress per sheet, problems and notes, and an event feed; the work can be stopped at any time.
- **Reports**: `tag_search_report.txt` / `.xlsx` and `extraction_summary.xlsx`.
- Uses several CPU cores (`Parallel workers`) for big files.

## Install and run

### Windows (no Python needed)

Download `process-tag-extractor-<version>-windows.zip` from the [latest release](../../releases/latest), unzip it, and double-click **`TagExtractor.exe`**.
A console window opens (keep it open) and your browser opens the app. Windows may show a SmartScreen warning because the file is not code-signed; choose *More info → Run anyway*.

### With Python (Windows / macOS / Linux)

Download `process-tag-extractor-<version>.zip` from the [latest release](../../releases/latest) (or clone this repo). You need Python 3; nothing else has to be installed.

```bash
python tag_helper.py
```

or double-click `run.bat` (Windows) / run `./run.sh` (macOS, Linux). The helper opens <http://127.0.0.1:8765> in your browser; keep the terminal window open and press `Ctrl+C` to quit.

Options: `--port 9000` (first port to try; if it is busy the next 19 are tried) and `--no-browser`.

## How to use

### Step 1: Search your tags

| Field | Meaning |
|---|---|
| **Big workbook (File 1)** | The large `.xlsx` with the history. Paste the full path or press *Browse*. |
| **Merge more workbooks** | Tick it and list further workbooks (one path per line). Their sheets are appended after File 1's sheets. |
| **Tag list (File 2)** | `.xlsx` with the tags in the first column. Tick *File 2 has a header row* to skip row 1. |
| **Output folder** | Leave empty to use a `tag_output` folder next to File 1. |
| **Sheet layout** | Where things are on each sheet (see below). Defaults are shown on the page. |
| **Ignore upper/lower case and spaces** | Off means an exact match. |

Press **Search tags**. You get the number of tags searched / found / not found and a table with the sheets each tag was found on.
Missing tags are explained (for example *"`12pi020.PV` not found as typed, but `12PI020.PV` exists on sheet `Unit12`"*).

**Sheet layout.** All sheets are assumed to share one layout. Defaults: date in column **C**, time in column **D**, first tag column **F**,
tag name in row **6**, description in row **7**, unit in row **11**, first data row **15**. Change them under *Sheet layout* if your export differs.

### Step 2: Choose the tags to extract

Pick *All the found tags* or *Only some tags*. In the second case type names or parts of names (one per line or comma separated).
The list shows exactly which tags will be extracted; press **Remove** next to a tag to leave it out and **Restore** to bring it back.

### Step 3: Extract the data

Choose the number of parallel workers (more is faster but uses more memory), optionally tick *Extract only from a timestamp* and give a start and/or end
(`dd-mm-yyyy hh:mm:ss`), then press **Extract data**. Open the *Live view* at the bottom of the page to follow the run.

### Output

Everything is saved in the output folder:

| File | Content |
|---|---|
| `tag_data.xlsx` | Sheet **Tag data** (timestamp + one column per tag; rows 1-3 = name / description / unit). `Dup N - <tag>` sheets hold repeated timestamps. Rows beyond Excel's per-sheet limit continue on a new sheet; more than 16,383 tags continue in `tag_data_part02.xlsx`, … |
| `extraction_summary.xlsx` | Summary of the run: per-tag results and repeated-timestamp counts. |
| `tag_search_report.txt` / `.xlsx` | Result of step 1 (which tag was found where; which base tag each sibling came from). |

With a time range the file names carry the range, for example `tag_data_from_01-01-2026_003000_to_02-04-2026_000000.xlsx`.

## Samples and tests

[`samples/`](samples) holds small workbooks with documented expected results ([`samples/README.md`](samples/README.md)): tag selection, base tags and siblings,
merging workbooks and repeated timestamps. To run all of those checks automatically:

```bash
python tests/smoke_test.py
```

## Security and privacy

- The helper listens on `127.0.0.1` only and rejects requests whose `Host` or `Origin` is not the local address, so other web pages cannot talk to it.
- Files are read in place; nothing is uploaded anywhere. The only files written are the reports and results in the output folder.

## Troubleshooting

- **"Helper not running" in the browser**: start `tag_helper.py` (or `TagExtractor.exe`) and open the address it prints.
- **The Browse button does nothing / says the dialog is unavailable**: your Python has no `tkinter`; paste the file paths instead.
- **A tag is "Not found" although it exists**: check the *Sheet layout* (tag-name row and first tag column) and try *Ignore upper/lower case and spaces*.
- **"reading stopped at row N … is empty"**: a sheet has a blank date/time cell in the middle of the data; fill it in the source and extract again.
- **Out of memory on huge files**: lower *Parallel workers*.
- **Port in use**: the helper automatically tries the next 19 ports; use the address printed in the console.

## Contributing

Issues and pull requests are welcome. Please run `python tests/smoke_test.py` before opening a pull request.

## License

[MIT](LICENSE) © 2026 Rushikesh Amale
