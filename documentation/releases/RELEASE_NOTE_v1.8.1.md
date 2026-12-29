# AnchorCast v1.8.1 — Presentation Reliability & Newest-First Detections

This maintenance release retains the global newest-first detection timeline and adds fixes to the **Presentations** library, editor, saved previews, deletion and PowerPoint import diagnostics. The application version remains **1.8.1**.

## Presentations remain usable after reopening

Imported decks are identified correctly after restarting AnchorCast. Legacy records without a type are normalized; existing managed image folders are reused and repaired where possible. Slide lists and thumbnails use actual saved filenames rather than assuming the converter always writes `slide-1.png`.

Custom-slide saves now wait for a successful disk acknowledgment before closing the editor. New images and backgrounds are copied to persistent media storage instead of saving temporary browser URLs. Older title/body layouts are normalized for preview and projection, and generated slide text preserves its colour/alignment aliases.

A missing or damaged asset is reported explicitly, with the library entry retained. **Expired blob URLs or files already lost cannot be reconstructed by this update.** Re-select those images or re-import the original deck.

## Deletion is saved before the card disappears

Imported and custom presentations are deleted from their correct persistent store. Deletion waits for confirmation; a storage error keeps the item in the library and displays an error. Current in-memory schedule entries referencing the removed deck are cleared. Existing saved schedule files are not silently rewritten.

Library writes use temporary files and atomic replacement, retaining previous JSON content in an adjacent `.bak` file. Corrupted library JSON is not silently replaced with an empty list.

## Cleaner library controls

**New**, **Import** and **Schedule** share the presentation-library toolbar. The per-presentation New button has been removed. Existing Edit and Delete row actions remain.

## Clearer PowerPoint import requirements

**Cross-platform discovery correction (r2):** interpreter candidate paths now follow the requested platform, even when tests run on a different operating system. This corrects the Windows-host failure in the simulated Mac Python-path check; it was not evidence of a missing Python installation. The installer version remains 1.8.1.

Import checks AnchorCast's bundled Python and system interpreter locations rather than relying only on PATH. It distinguishes an unavailable interpreter from unavailable packages or conversion tools, and reports converter errors in a dialog that remains visible until dismissed.

Windows PowerPoint automation remains an available conversion route. LibreOffice application paths are detected on macOS; PDF rendering can use Poppler or PyMuPDF when installed. The basic `.pptx` Python fallback uses python-pptx/Pillow and explicitly warns that complex layouts, charts, animations and styling may differ. Python alone is not a full PowerPoint renderer. No package installation or network download is performed by the importer.

The Python helper is staged into writable local storage so an external interpreter does not need to read a virtual `app.asar` path.

## Global detection ordering retained

Confirmed Scriptures and Suggestions / Review remain in one newest-first timeline. Genuine new evidence can move its existing card upward without duplication. Suggestions stay amber and explicitly unconfirmed; changing position does not authorize Auto projection. The 60%, 75% and 85% thresholds, grouping, legitimate repeated references and preserved History are unchanged.

## Manual source update

Copy the complete files in this package into their matching project locations, then add the included `PRESENTATION_MAIN_HOOK.txt` block once inside the main application's `src/main.js` block. See `MANUAL_PRESENTATIONS_FIX_v1.8.1.md` for the exact location. The full main file is intentionally not supplied, so SMTP and other local native edits are not overwritten.

No new Node dependency or preload change is needed on the supported v1.8.1 baseline. Python packages and native converters are still required for the respective import routes. Rebuild installers to distribute this source update.

## Validation limits

The focused tests cover library reload/deletion, numeric IDs, managed paths, failed/corrupt saves, temporary assets, interpreter fallback, genuine synthetic PPTX/PDF conversion, editor acknowledgment and browser previews. The previous detection, History, registration and timer regression tests also run.

Testing uses Linux Node/Chromium and synthetic documents. Electron IPC/media serving are simulated for browser checks; native Windows PowerPoint automation and native macOS/Windows installers are not tested. This patch does not address the separate Intel Mac Settings-window loop or the earlier macOS audio-duration/path test failures.
