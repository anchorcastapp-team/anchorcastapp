# AnchorCast v1.9.0 — Registration, Whisper and Presentation Reliability

**Status: Unreleased — prepared for the upcoming v1.9.0 release.**

This release builds on the already-released **v1.8.1**. **v1.8.2 was not released**; its development work is consolidated into v1.9.0. This includes registration and macOS Whisper setup corrections, expiration of incomplete Scripture prompts, bundled PDF rendering, and fixes to the **Presentations** library, editor, saved previews, deletion and PowerPoint import diagnostics.

## Recording duration and trimming correction

Recording inspection now measures the actual decoded audio samples. Previously, it used FFmpeg's progress timestamp as the exact duration; different encoder builds could report a shorter timestamp and incorrectly reject an unchanged full recording as an out-of-range trim. Both ordinary MP3s and the recorder's pipe-written MP3s use the corrected sample count.

Audio is processed in small streamed chunks and discarded after counting. Original recordings remain unchanged, and existing trim boundaries, source-identity checks, cancellation and duration caching remain active. Failed or incomplete decoding cannot create a cached duration. Recorder and synthetic voiceover tests now also discover the bundled encoder on Windows and macOS.

The source remains **v1.9.0 — Unreleased**. See `COMPLETE_PROJECT_TEST_RESULTS.json` for the exact checks and limitations of this revision. Run `npm run test:audio` and `npm test` on the intended build machine before rebuilding installers.

## Registration and Whisper maintenance update

The registration failure, macOS Whisper setup crash and persistent incomplete-Scripture waiting status are addressed in the v1.9.0 source. The released v1.8.0 and v1.8.1 history is retained.

Local Whisper setup uses Python directly on macOS and Windows, so a Mac never enters the Windows `cmd.exe` setup path. Settings → Audio → General now offers progress, cancellation, retry and dependency guidance. Missing packages are installed in a per-user environment. Model downloads, active model selection and server readiness share one controlled workflow; success is reported only after the local server is ready. Download buttons for model names such as `small.en` work correctly.

Registration requests use a separate HTTPS service. The service now supports Gmail SMTP with a Google App Password and required TLS, including a no-email authentication check before deployment. Provider credentials and signing secrets remain on that service, while the app carries public verification keys. Existing registrations and signing keys remain compatible when changing mail providers. Activation links can be pasted into the app if the OS does not open them; license-file imports now verify and persist registration before reporting success. Storage failures stay visible. Generic installer builds exclude the standalone backend.

**Build prerequisite:** preserve the working service endpoint and matching public verification key in `src/registration-service.json`. The registration service and admin dashboard are maintained in separate repositories; their credentials and private signing key are not part of this desktop source. The installer build hook rejects the empty public configuration template. Test actual email/activation from the intended installed build before publishing. Follow [GITHUB_UPDATE_GUIDE.md](GITHUB_UPDATE_GUIDE.md) for the current import and build steps.

Incomplete Scripture prompts clear after 15 seconds without progress, capped at 30 seconds; ambiguous passage prompts clear after 45 seconds. No incomplete reference becomes an automatic guessed projection. The existing global detection order, review-only suggestions and saved history are retained.

## Built-in PDF import

PDF imports now try an offline, bundled **PDF.js** renderer before external converters. With the renderer included in the installer, Windows and macOS operators do not need to install PyMuPDF, Poppler, Homebrew or a separate Python package just to import a PDF.

A local progress window shows the page being rendered and provides **Cancel**. Only complete conversions enter the saved presentation library. The original PDF is unchanged; cancellation removes unfinished slide images. Password-protected, malformed and unsupported form documents receive specific messages. PDF pages become static slide images.

The complete source includes staged PDF.js browser resources under `assets/pdfjs` and the `beforePack` checks in the desktop installer configurations. Keep the pinned `pdfjs-dist` dependency and its matching resources together. Follow [GITHUB_UPDATE_GUIDE.md](GITHUB_UPDATE_GUIDE.md) for current verification and builds. Existing EXE/DMG downloads must be rebuilt to include the renderer.

**Validation status:** source checks and regression results for this package are recorded in `COMPLETE_PROJECT_TEST_RESULTS.json`. Run the native Electron conversion test on the intended build machine before publication; the v1.9.0 Windows/macOS installers have not been tested here.

## PDF import compatibility correction

The renderer now releases its PDF.js loading task rather than calling `pdf.destroy()` on the resolved document. This corrects the cleanup failure reported during the Windows native conversion test and is shared by Windows and macOS. It does not require a different PDF.js version or a separate Python installation.

Cancellation, password errors and normal completion share a single cleanup operation. The process-reload test now writes an exact, uncoloured result so colour-enabled terminals do not turn the correct slide count into a false failure.

The current manifest verifies the v1.9.0 source. Each distributed installer must include the renderer assets and build guard; the complete project includes these configuration entries. The real Electron conversion test remains a required local release check.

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

**Cross-platform discovery correction (r2):** interpreter candidate paths now follow the requested platform, even when tests run on a different operating system. This corrects the Windows-host failure in the simulated Mac Python-path check; it was not evidence of a missing Python installation. This discovery correction is included in v1.9.0.

Import checks AnchorCast's bundled Python and system interpreter locations rather than relying only on PATH. It distinguishes an unavailable interpreter from unavailable packages or conversion tools, and reports converter errors in a dialog that remains visible until dismissed.

Windows PowerPoint automation remains an available conversion route. LibreOffice application paths are detected on macOS; PDF rendering first uses the bundled renderer, with Poppler or PyMuPDF retained as installed fallbacks. The basic `.pptx` Python fallback uses python-pptx/Pillow and explicitly warns that complex layouts, charts, animations and styling may differ. Python alone is not a full PowerPoint renderer. No package installation or network download is performed by the importer.

The Python helper is staged into writable local storage so an external interpreter does not need to read a virtual `app.asar` path.

## Global detection ordering retained

Confirmed Scriptures and Suggestions / Review remain in one newest-first timeline. Genuine new evidence can move its existing card upward without duplication. Suggestions stay amber and explicitly unconfirmed; changing position does not authorize Auto projection. The 60%, 75% and 85% thresholds, grouping, legitimate repeated references and preserved History are unchanged.

## Upgrading from v1.8.1

The presentation persistence patch and its latest Python path correction are included together in v1.9.0. The already-released global detection-ordering behavior is retained.

For source builds, use the complete v1.9.0 project and preserve your working public registration configuration and local native build inputs as described in [GITHUB_UPDATE_GUIDE.md](GITHUB_UPDATE_GUIDE.md). The required presentation-library hook is already installed **once** inside the main application's `src/main.js` block; do not add another copy.

The application's package and root lockfile metadata, displayed version labels and diagnostic `appVersion` now target **1.9.0**. Dependency versions and internal feature-revision identifiers retain their existing values. See [V1.9.0_RELEASE_UPDATE_README.md](V1.9.0_RELEASE_UPDATE_README.md) for the release preparation scope and verification steps, then rebuild the installers.

PDF.js is a new build dependency staged as installer assets; no preload change is needed on the supported baseline. Python packages and native converters remain optional fallback or Office-conversion dependencies, not requirements for the bundled PDF route. The current maintenance patch replaces the desktop SMTP code with the configured HTTPS registration service. Existing data paths, recordings and presentation libraries are retained.

## Source repository cleanup

Mac Full and Light installer configurations now respect the architecture selected by the existing ARM64 and Intel npm commands. The configured installer formats, resource paths and hooks are retained; native installers still require platform testing.

The complete source now retires superseded patch installers, old patch manifests, instructions and historical test-report files. Current build helpers, source-integrity verification, regression tests and fixtures remain. Released notes are preserved under `documentation/releases/`, while `CHANGELOG.md` retains the release history. Use the cleanup helper described in the GitHub update guide when copying into an older checkout so obsolete files are also removed safely.

## Validation limits

The executed Node suite covers library reload/deletion, numeric IDs, managed paths, failed/corrupt saves, temporary assets, interpreter fallback, editor acknowledgment, detection, History, registration, timers and recording behavior. Its native interfaces use controlled fixtures where a platform dependency is unavailable. Synthetic recording integration cases use actual local FFmpeg encoding and decoding.

Optional real Electron PDF conversion, native PowerPoint/LibreOffice conversion and browser component scripts remain available for the build machine. Those conversion and Chromium component checks were not executed successfully during this cleanup. The three refreshed detection UI scripts passed Python and embedded-JavaScript syntax checks; this environment did not have a working Chromium executable.

Current checks and their execution environment are documented in `COMPLETE_PROJECT_TEST_RESULTS.json`. Earlier patch reports describe their original Linux/Chromium and simulated Electron test scope and have been retired from the clean source package. Previously reported macOS smoke-test success is evidence for that tested development build; it does not replace testing the rebuilt v1.9.0 installers. Native Windows PowerPoint automation and native macOS/Windows installers have not been tested as part of this source version update. The separate Intel Mac Settings-window loop and the earlier macOS audio-duration/path test failures are not claimed as fixed.

Published installers remain available from [GitHub Releases](https://github.com/anchorcastapp-team/anchorcastapp/releases) and [SourceForge](https://sourceforge.net/projects/anchorcastapp/files/). The v1.9.0 installers will be added when this release is published.
