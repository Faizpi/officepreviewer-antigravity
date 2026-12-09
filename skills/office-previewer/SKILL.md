---
name: office-previewer
description: >
  Open and preview local Microsoft Word (.docx, .doc, .rtf), Excel/CSV (.xlsx, .xlsm, .xls, .csv, .tsv),
  PDF (.pdf), and PowerPoint (.pptx, .ppt, .ppsx) files directly inside Antigravity's Office Previewer
  sidepanel or full-page studio view, with automatic recommendations of the newest files on this PC
  plus a local folder browser and native Windows file picker.
---

# Office Document Previewer

Use the **`office-previewer_viewer`** MCP server tool **`open_preview`** to render local Word, Excel, PDF, and PowerPoint files interactively inside Antigravity.

## Supported Formats

- **Word**: `.docx`, `.doc`, `.rtf` (exact print pagination via Microsoft Word COM PDF cache, with structured text fallback for `.docx`)
- **Excel / Spreadsheet**: `.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv` (interactive multi-sheet table viewer with search and pagination; `.xls` converted cleanly via Excel COM cache)
- **PDF**: `.pdf` (exact page rendering with selectable text layer, outline, thumbnails, and full-text search)
- **PowerPoint**: `.pptx`, `.ppt`, `.ppsx`, `.pps` (exact slide rendering via Microsoft PowerPoint COM PDF cache, slide thumbnail rail, slide outline, selectable text, and search across slides; XML text fallback for `.pptx`)

## How Users Can Open Files

1. **Directly in the Sidepanel (`aux_pane`) or Sidebar (`global`)**: Open **Office Previewer** with no arguments to see automatic recommendations of all newest Word, Excel, PDF, and PowerPoint files on this PC (combining Viewer History, Windows Recent Items, Downloads, Documents, Desktop, OneDrive, and local workspace folders).
2. **Pick Any Local File**: Click **Pilih dari PC...** to open the native Windows Explorer file picker dialog, switch to **Jelajahi Folder PC** to browse drives and local folders inside Antigravity, or paste any absolute local file path.
3. **From Chat**: Call `open_preview(path="C:/path/to/file.pptx", page=1)` (or `sheet="Sheet1"` for Excel files, or `open_preview()` with no arguments to launch the PC recent-files picker).

## Guidelines

- Pass any absolute local path on the PC (for example `C:/Users/<username>/Downloads/deck.pptx`).
- Skip temporary Office lock files starting with `~$`.
- Cached PDF and spreadsheet conversions are stored persistently in `${PLUGIN_DATA}/pdf_cache` and `${PLUGIN_DATA}/sheet_cache`.
