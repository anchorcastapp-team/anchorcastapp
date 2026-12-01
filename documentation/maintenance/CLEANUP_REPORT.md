# AnchorCast v1.9.0 — source cleanup report

**Release status: Unreleased.** This is the complete public desktop application and website source. The registration service and admin dashboard remain in their existing separate repositories.

**Scope of this report:** the inventory and 875-test results below describe the initial clean-source revision (r1). The later r2 recording-duration correction changes `src/recording-branding.js`, adds a duration regression suite, and updates encoder discovery, the audio test command and current release documentation. Use the root `COMPLETE_PROJECT_TEST_RESULTS.json` for r2 validation; the historical cleanup results below are not a fresh r2 run.

## Cleanup result

The baseline was the previously supplied `AnchorCast_v1.9.0_GitHub_Project.zip` (SHA-256 `65b08a42c40f9a05284bf4333efce071252a3cc2516cec47ce6888be1128aa00`). The cleaned archive replaces that source package.

| Item | Result |
| --- | --- |
| Original source files | 535 |
| Clean source files | 459 |
| Files at the repository root | 106 → 35 |
| Obsolete files retired | 84 |
| Files relocated and preserved byte-for-byte | 6 |
| New current tools, tests and documentation | 8 |
| Dependency lockfile | Unchanged from the original v1.9.0 package |
| Released changelog history | Unchanged from the v1.8.1 heading onward |

Historical test reports are removed because they describe earlier patch packages. `COMPLETE_PROJECT_TEST_RESULTS.json` now describes the checks performed on this clean source. The active `MAINTENANCE_PATCH_MANIFEST.json` and `PRESENTATIONS_PATCH_MANIFEST.json` remain: the current source verifiers and build checks still use them.

## Current behavior and build inputs retained

The application still includes the registration client, cross-platform Whisper setup, expiring incomplete-reference prompts, unified detection timeline, presentation persistence, bundled PDF renderer, recording, voiceovers, trimming, timers, remote control and NDI source. The public website and its privacy notice remain under `docs/`; the SourceForge badges remain in the root README.

Only one file under `src/` changed during this cleanup: an obsolete recording-controls repair message now tells the operator to reinstall the complete update, instead of running a retired patch installer. Runtime feature logic, the public registration configuration, application data paths and the dependency graph were not changed by the cleanup.

Old installer/verifier scripts and tests of those retired installers were removed. Current runtime tests remain, including useful tests whose filenames contain an old version. Recording tests now exercise the shipped preload APIs directly and no longer require an obsolete patch installer to exist. The default `npm test` command runs all 29 current Node test files; `npm run test:maintenance` remains a focused subset.

### Mac architecture correction

The Mac Full and Light configuration files contained architecture overrides that could defeat an explicit ARM64 or Intel command. Those overrides were removed so the existing npm command selects the target architecture. Six tests using the locked electron-builder implementation confirm Full, Light and Update target selection. Installer formats, resource paths, hooks, signing settings and publishing settings were retained. Windows, Update and Timer configuration files are unchanged.

Both platforms still need their own dependencies and native build inputs. Preserve your tested `python/`, `models/` when building Full, and `ndi-addon/build/` locally. Run `npm ci` on each build machine. Separate ARM64 and Intel installers are supported by the retained commands; no universal-Mac result is claimed.

The archive contains an empty `src/registration-service.json` template. Import your existing public endpoint and verification keys as described in `GITHUB_UPDATE_GUIDE.md` before committing or building. Do not generate a new signing identity for this cleanup. Credentials and private keys remain outside the public project.

## Verification results

| Check | Result and scope |
| --- | --- |
| Full Node regression suite | 875 passed, 0 failed, 0 skipped on Linux |
| Python Whisper HTTP handler | 2 passed, using controlled speech-engine modules |
| Build-target selection | 6 passed; included in the 875 tests |
| Cleanup helper regression tests | 9 passed; included in the 875 tests |
| Audio integration | Actual local FFmpeg encoding/decoding and ffprobe metadata checks passed |
| Source and PDF checks | Maintenance, presentation and bundled-PDF verifiers passed; eight main-app installer configurations checked |
| Registration build guard | Correctly rejects the supplied empty public configuration template |
| Detection UI script syntax | Three Python scripts and their 54 embedded JavaScript blocks parsed |
| Browser component execution | Not completed: this environment has no working Chromium executable |
| Native Windows/macOS installers | Not built, signed, installed or tested for this archive |

The Node suite uses real temporary files, signatures, child-process errors and controlled DOM/native interfaces where appropriate. Its source-level checks are not proof that a rebuilt native installer works. The optional real Electron PDF, PowerPoint/LibreOffice, browser and microphone/Whisper model tests remain available for the intended build machine. No live registration request, email, model download, GitHub write or deployment was performed for this cleanup.

The three detection browser tests were updated to the current unified timeline and diagnostic identifiers. Ordering, promotion, focus, scrolling, passage expansion, threshold, history and manual-output assertions remain. Their browser assertions need execution after installing Playwright and a working Chromium executable; only syntax was validated here.

### Existing-checkout migration check

An independent check extracted the original 535-file archive, overlaid the clean source and ran the actual cleanup CLI. Default invocation left every byte unchanged and created no backup. Applying cleanup archived 90 unchanged legacy paths outside the project and verified every backup byte. The resulting tree matched the 458-file clean snapshot at that point; this report is the additional final source file. The working registration configuration was unchanged.

## Updating an existing checkout

A fresh extraction already has the clean structure. Copying files over an old checkout leaves the old files behind. After following the configuration-preserving copy steps in `GITHUB_UPDATE_GUIDE.md`, preview the explicit cleanup list:

```bash
node scripts/clean-legacy-files.cjs
```

Then apply the reviewed list:

```bash
node scripts/clean-legacy-files.cjs --apply
```

The helper matches explicit filenames and known file hashes, allowing normal Windows text line endings. It preserves locally modified files, symlinks and unrelated files for manual review. Before removing any eligible files, it creates verified copies and a backup index in a sibling `anchorcastapp-legacy-backup-*` directory outside the checkout. Keep that backup until your update is reviewed. It does not delete runtime folders or alter the public registration configuration.

The allowlist has 92 entries: 84 retired files, six relocated root files, and two superseded unpublished v1.8.2 release guides that may exist in an older checkout. The two v1.8.2 guides were already absent from the baseline v1.9.0 ZIP.

## Files relocated without content changes

| Original path | Current path |
| --- | --- |
| `RELEASE_NOTE_v1.4.0.md` | `documentation/releases/RELEASE_NOTE_v1.4.0.md` |
| `RELEASE_NOTE_v1.7.0.md` | `documentation/releases/RELEASE_NOTE_v1.7.0.md` |
| `RELEASE_NOTE_v1.7.1.md` | `documentation/releases/RELEASE_NOTE_v1.7.1.md` |
| `RELEASE_NOTE_v1.8.0.md` | `documentation/releases/RELEASE_NOTE_v1.8.0.md` |
| `RELEASE_NOTE_v1.8.1.md` | `documentation/releases/RELEASE_NOTE_v1.8.1.md` |
| `adaptive_schema.sql` | `documentation/design/adaptive_schema.sql` |

The SQL file is retained as future design documentation; the current adaptive-memory implementation uses JSON storage.

## Files retired from the baseline

### Repository root

```text
AUDIO_UI_INSTALL_AND_TEST_NOTES.md
AUDIO_UI_PATCH_MANIFEST.json
AUDIO_UI_TEST_RESULTS.json
AnchorCast_README.md
CHANGELOG_v1.8.1_ENTRY.md
DETECTION_TEST_RESULTS.json
MAINTENANCE_FIX_README_v1.8.2.md
MAINTENANCE_TEST_RESULTS.json
MANUAL_INSTALL_v1.8.1.md
MANUAL_PRESENTATIONS_FIX_v1.8.1.md
NETWORK_REGISTRATION_FIX.md
NETWORK_REGISTRATION_TEST_RESULTS.json
PDF_BUILD_CONFIG_SNIPPET.txt
PDF_LIFECYCLE_FIX_TEST_RESULTS.json
PDF_LIFECYCLE_FIX_v1.8.2.md
PDF_RENDERER_INSTALL_v1.8.2.md
PDF_RENDERER_TEST_RESULTS.json
PRESENTATIONS_TEST_RESULTS.json
PRESENTATION_MAIN_HOOK.txt
PRESENTATION_PYTHON_PATH_FIX_NOTES.md
PRESENTATION_PYTHON_PATH_TEST_RESULTS.json
README_v1.8.1_PATCH.md
RECORDER_INDICATOR_NOTES.md
RECORDER_INDICATOR_PATCH_MANIFEST.json
RECORDER_INDICATOR_TEST_RESULTS.json
RECORDER_WINDOW_FIX_NOTES.md
RECORDER_WINDOW_PATCH_MANIFEST.json
RECORDER_WINDOW_TEST_RESULTS.json
RECORDING_TRIM_MANIFEST.json
RECORDING_TRIM_NOTES.md
RECORDING_TRIM_TEST_RESULTS.json
REGISTRATION_STARTUP_FIX.md
REGISTRATION_TEST_RESULTS.json
RELEASE_NOTE_v1.7.2.md
SCRIPTURE_DETECTION_FIX.md
TIMER_OVERTIME_TEST_RESULTS.json
TIMER_PROJECTION_VISIBILITY_FIX.md
TIMER_VISIBILITY_TEST_RESULTS.json
TRANSCRIPTION_REGISTRATION_FIX.md
TRANSCRIPTION_REGISTRATION_TEST_RESULTS.json
V1.7.1_PATCH_MANIFEST.json
V1.7.1_TIMER_OVERTIME_FIX.md
V1.7.2_GROUPING_FIX.md
V1.7.2_GROUPING_TEST_RESULTS.json
V1.7.2_INSTALL_AND_TEST_NOTES.md
V1.7.2_PATCH_MANIFEST.json
V1.7.2_TEST_RESULTS.json
V1.8.1_MANUAL_MANIFEST.json
V1.8.1_MANUAL_VALIDATION.json
V1.8.1_PATCH_MANIFEST.json
V1.8.1_TEST_RESULTS.json
V8_AUDIO_ASSETS_PATH_NOTES.md
V8_AUDIO_ASSETS_PATH_TEST_RESULTS.json
V8_INSTALL_AND_TEST_NOTES.md
V8_PATCH_MANIFEST.json
V8_TEST_RESULTS.json
VOICEOVER_SCRIPT_ONLY_MANIFEST.json
VOICEOVER_SCRIPT_ONLY_NOTES.md
VOICEOVER_SCRIPT_ONLY_TEST_RESULTS.json
main.py
proj.js
projection-extract.js
pyproject.toml
replit.md
run_whisper_setup.ps1
```

### Scripts and obsolete fixture

```text
scripts/apply-v1.8.1.cjs
scripts/fixtures/detection-order-v1.8.0.js.txt
scripts/install-audio-recorder.cjs
scripts/install-recording-trim.cjs
scripts/install-v8.cjs
scripts/run-v1.8.1-tests.cjs
scripts/test-v1.8.1-patch.cjs
scripts/verify-audio-recorder.cjs
scripts/verify-detection-patch.cjs
scripts/verify-recorder-indicator.cjs
scripts/verify-recorder-window.cjs
scripts/verify-recording-trim.cjs
scripts/verify-registration-patch.cjs
scripts/verify-v1.7.1-patch.cjs
scripts/verify-v1.7.2-patch.cjs
scripts/verify-v1.8.1-manual.cjs
scripts/verify-v1.8.1.cjs
scripts/verify-v8.cjs
scripts/verify-voiceover-script-only.cjs
```

### Additional obsolete unpublished-release guides recognized by the helper

| Old path | Current guide |
| --- | --- |
| `RELEASE_NOTE_v1.8.2.md` | `RELEASE_NOTE_v1.9.0.md` |
| `V1.8.2_RELEASE_UPDATE_README.md` | `V1.9.0_RELEASE_UPDATE_README.md` |

## Files that should remain

Keep `package.json`, `package-lock.json`, all `electron-builder-*.json`, the two active source manifests, `SOURCE_PROVENANCE.json`, the current test report, `RELEASE_NOTE_v1.9.0.md`, and the build/release guides. Keep the current `scripts/` tests, fixtures, preparation hooks, native input checks and PDF resources. The `setup_whisper.bat`, `setup_whisper.sh` and `install-dependencies.bat` resources remain referenced by installer configurations; this cleanup does not remove them. The fixed in-app Whisper workflow uses `src/whisper-setup.js`.

Before publication, verify registration and activation, first-time Whisper setup/cancellation/retry and microphone transcription, native PDF import/restart/delete, recording and timers, NDI output, and signing/notarization in each intended installer. Keep v1.9.0 marked Unreleased until that release process is complete.
