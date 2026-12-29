# AnchorCast 1.9.0 — clean GitHub project

This folder contains the complete public **anchorcastapp** project: the Electron application, renderer, Python helper, staged offline PDF renderer, Windows/macOS build configurations, NDI addon source, website under `docs/`, tests and GitHub source-check workflow.

It is assembled from your supplied `Anchorcast_lastest(1).zip`, the matching registration/Whisper/detection maintenance patch, and the current public repository's missing source files. It targets the upcoming **v1.9.0** release. The work previously labelled v1.8.2 was never released; it is included in v1.9.0. The source provenance and current validation results are recorded in `SOURCE_PROVENANCE.json` and `COMPLETE_PROJECT_TEST_RESULTS.json`. Obsolete patch installers, patch manifests, instructions and historical test reports have been retired. Current behavior tests and active source-integrity manifests remain in the project.

## Keep the deployed services separate

| Project | Source location | What to do |
| --- | --- | --- |
| Desktop app and public website | This `anchorcastapp` folder; website root is `docs` | Copy these source files into your existing AnchorCast checkout and commit them. |
| Registration service | Your existing separate registration-service repository | Keep its working deployment and environment settings. Its source is not replaced by this archive. |
| Admin dashboard | Your existing separate admin-dashboard repository | Keep its working deployment, owner credentials and environment settings. Its source is not replaced by this archive. |

The public website includes the current privacy notice. The two SourceForge badges are in `README.md`; no badge script has been added to the website.

## What stays on your machine

The following are intentionally excluded from Git and this source archive:

- `node_modules/`, generated installers and build output.
- Bundled `python/`, downloaded speech `models/`, and compiled files under `ndi-addon/build/`.
- SMTP passwords, server environment files, private registration keys, admin credentials, Apple signing certificates and signing passwords.
- Existing user registration, presentations, settings, Bible libraries, recordings and model caches.

The **public** file `src/registration-service.json` belongs in the desktop source. It contains only the HTTPS endpoint and public verification keys. The archive supplies an empty template because the production public key was not included in the source upload. Import the working file before committing or building; do not generate another signing key for this update.

## Release numbering

`package.json`, both application-version fields in `package-lock.json`, the app screens and diagnostics, and the current verification manifests use **1.9.0**. The changelog marks v1.9.0 **Unreleased** until you publish it. The released v1.8.0 and v1.8.1 entries remain historical records.

Use `RELEASE_NOTE_v1.9.0.md` for the next release description and `V1.9.0_RELEASE_UPDATE_README.md` for the version-update scope. Released notes are preserved under [documentation/releases/](documentation/releases/README.md). Earlier patch reports describe their original development packages and have been removed from this clean source; the current test report records this package's actual checks.

A file copy into an existing checkout leaves obsolete files behind. Use the reviewed cleanup helper in step 4 to remove its explicitly listed legacy files after preserving any unique local notes. A fresh extraction already has the cleaned structure.

## 1. Extract into a new folder

Keep your working project available while you prepare the update. The ZIP contains a top-level `anchorcastapp` folder. Its contents go at the repository root, beside `package.json`; do not put another `anchorcastapp` folder inside the existing repository.

Before copying, run `git status --short` in your existing checkout. Preserve any uncommitted work that is not represented by this package. The merge commands below do not delete your Git history or unrelated files.

## 2. Import the working public registration configuration

Run the helper in the newly extracted source folder. Point `--from` at the project where registration already works.

### macOS

```bash
cd "/absolute/path/to/extracted/anchorcastapp"
node scripts/import-registration-config.cjs \
  --from="/absolute/path/to/your/working/anchorcastapp" \
  --expected-key-id=34a63f7f953ab68e5e846fa6
```

### Windows PowerShell

```powershell
Set-Location "C:\absolute\path\to\extracted\anchorcastapp"
node scripts/import-registration-config.cjs --from="C:\Coding\Java\AnchorCast" --expected-key-id=34a63f7f953ab68e5e846fa6
if ($LASTEXITCODE -ne 0) { throw "Public registration configuration was not imported." }
```

The optional expected ID is the public key ID you reported from your working production endpoint. If you intentionally rotated the signing key later, use the new verified ID. The helper checks the fingerprint of every key, retains all verification keys, and refuses a different already configured destination. It reads no private key or environment file and sends no request or email.

Successful output lists the endpoint and public key IDs. It must include `https://registration.anchorcastapp.com/api/register` and the expected ID for your existing setup.

## 3. Merge into your Git checkout

Use a branch so you can inspect the complete update before merging it into `main`.

### macOS

Set both variables to real folders. `ANCHORCAST_NEW_SOURCE` is the extracted folder after the public configuration import above.

```bash
ANCHORCAST_NEW_SOURCE="/absolute/path/to/extracted/anchorcastapp"
ANCHORCAST_REPOSITORY="/absolute/path/to/your/Git/anchorcastapp"

cd "$ANCHORCAST_REPOSITORY"
git switch -c update/anchorcast-1.9.0-complete

rsync -av \
  --exclude='.git/' \
  --exclude='src/registration-service.json' \
  "$ANCHORCAST_NEW_SOURCE/" "$ANCHORCAST_REPOSITORY/"

if [ ! -f src/registration-service.json ]; then
  cp "$ANCHORCAST_NEW_SOURCE/src/registration-service.json" src/registration-service.json
fi
node scripts/import-registration-config.cjs --from="$ANCHORCAST_NEW_SOURCE"
```

Stop if the import reports conflicting keys. The helper intentionally preserves a different existing destination configuration rather than overwriting it.

### Windows PowerShell

```powershell
$AnchorCastNewSource = "C:\absolute\path\to\extracted\anchorcastapp"
$AnchorCastRepository = "C:\Coding\Java\AnchorCast"

Set-Location $AnchorCastRepository
git switch -c update/anchorcast-1.9.0-complete
if ($LASTEXITCODE -ne 0) { throw "Could not create the update branch." }

robocopy $AnchorCastNewSource $AnchorCastRepository /E /XD .git node_modules dist /XF registration-service.json
if ($LASTEXITCODE -ge 8) { throw "Source copy failed." }

if (-not (Test-Path "src\registration-service.json")) {
  Copy-Item "$AnchorCastNewSource\src\registration-service.json" "src\registration-service.json"
}
node scripts/import-registration-config.cjs --from="$AnchorCastNewSource"
if ($LASTEXITCODE -ne 0) { throw "Registration configuration needs review." }
```

Both copies include the hidden `.github`, `.gitignore` and `.gitattributes` files. Neither command uses a mirror/delete option. Keep your existing native runtime folders in place.

## 4. Remove obsolete files left in an existing checkout

Run the following from the updated repository root after the source copy. The default command previews the explicit removal list without changing files:

```bash
node scripts/clean-legacy-files.cjs
```

Review the proposed files, including any local changes or notes you want to retain. Then apply the cleanup:

```bash
node scripts/clean-legacy-files.cjs --apply
```

The helper removes only allowlisted files whose content matches the known legacy version (with text line endings normalized). Locally modified files are reported and left in place for manual review. It backs up matching files outside the project before removing them. Keep the reported backup until you have reviewed the update. It does not use wildcard deletion or mirror the project, and it leaves the working registration configuration, native runtime folders and unrelated files in place. Released notes now live in `documentation/releases/`; their obsolete root copies are cleanup candidates.

Do not replace these commands with a recursive delete of `scripts/`, all JSON files, or all versioned filenames. Some regression tests still carry the version of the bug they protect against.

The [cleanup report](documentation/maintenance/CLEANUP_REPORT.md) contains the exact retired and relocated file list, migration behavior, and current validation results.

## 5. Install and verify the public project

Use Node.js 24 for the supplied checks. Run these from the updated repository root:

```bash
npm ci
node scripts/verify-maintenance-fix.cjs
node scripts/verify-presentations.cjs
node scripts/verify-pdf-renderer.cjs --platform=all
npm test
```

`npm test` runs the current full regression suite. Audio integration cases use local FFmpeg tools; the MP3 metadata case explicitly skips if `ffprobe` is unavailable. You can set `AUDIO_TEST_FFMPEG` and `AUDIO_TEST_FFPROBE` to installed test executables. Browser component scripts are optional developer checks requiring Python Playwright and a working Chromium executable specified by `CHROMIUM_PATH`. `npm run test:maintenance` remains available for the focused maintenance regressions. These checks no longer require the private registration-service or dashboard repositories. `npm ci` installs this project's locked dependencies; run it on the build machine so Electron and FFmpeg are installed for that machine. Do not copy Windows `node_modules` onto the Mac.

For a source checkout that has not yet imported its public registration config, `npm run verify:source` is available. It deliberately skips production configuration readiness. Installer builds still reject the empty template.

`MAINTENANCE_PATCH_MANIFEST.json` and `PRESENTATIONS_PATCH_MANIFEST.json` describe this assembled source. Later intentional code changes need corresponding reviewed manifest updates. Do not replace these manifests with an earlier patch's versions.

## 6. Commit and push your branch

```bash
git status --short
git diff --stat
git add .
git diff --cached --stat
git commit -m "Update AnchorCast to complete v1.9.0 source and fixes"
git push -u origin update/anchorcast-1.9.0-complete
```

Review the staged files before committing. `src/registration-service.json` should be included; private keys and environment files must not be included. `.gitignore` does not untrack files that were already committed, so review any pre-existing tracked runtime or credential files separately.

Open a pull request for that branch and merge it after the source checks pass. Your website's existing Vercel project should keep `docs` as its root. Merging a connected production branch can trigger its normal website deployment; the two separately connected service repositories remain independent.

The new `anchorcastapp.yml` workflow runs source and regression checks with read-only repository permissions. It does not publish installers or contact the registration provider. The existing notarization workflow remains manual; it operates on an explicitly selected release asset and is not a build workflow.

## 7. Prepare the M3 Mac installer inputs

The source archive includes the Mac icon, NDI source and build configuration. It cannot include the Python runtime, speech models or compiled NDI binaries that currently live on your Mac.

| Local input | Light | Full |
| --- | --- | --- |
| Working `src/registration-service.json` | Required | Required |
| ARM64 Electron/FFmpeg from `npm ci` | Required | Required |
| Your compatible `python/` folder with Whisper packages | Required | Required |
| `ndi-addon/build/Release/ndi_sender.node` and `libndi.dylib` | Required by the existing installer configuration | Required by the existing installer configuration |
| Complete `models/models--Systran--faster-whisper-small.en/` cache | Download in the app | Required for the offline Full edition |

**Light still bundles Python; it omits the bundled speech model.** Preserve the tested `python/` and native NDI build folder from your current Mac checkout. Preserve `models/` as well when building Full. If these folders exist only in the working checkout, copy those folders locally; they stay ignored by Git.

If the NDI binaries need rebuilding, install the NDI SDK for Apple and Xcode Command Line Tools, then use the recovered Mac build script:

```bash
bash ndi-addon/build-ndi.sh --arch=arm64
```

The script requires this project's installed Electron, links to the Mac SDK, copies `libndi.dylib`, checks binary architecture and verifies loading in the matching Electron runtime. It does not fall back to a system-Node build. Native compilation must be checked on the Mac; it was not executed while assembling this archive.

Verify Light inputs and run the established build command:

```bash
node scripts/verify-mac-build-inputs.cjs --arch=arm64 --variant=light
npm run build:mac:light:arm
```

For Full, after supplying the complete bundled model cache:

```bash
node scripts/verify-mac-build-inputs.cjs --arch=arm64 --variant=full
npm run build:mac:full:arm
```

These npm build commands retain your preparation, PDF/registration guard and Python-copy hooks. The commands use `--publish never`. They produce build artifacts under `dist/`; this does not itself establish successful signing or notarization.

The old `setup_whisper.bat`/`.sh` resource files are retained for compatibility, but the current in-app setup/download/retry flow uses `src/whisper-setup.js` and direct Python invocation. Do not use the old scripts to test the fixed in-app flow.

## 8. Windows and Intel Mac builds

Use the same clean source on both platforms, with each machine's matching native runtime files. Run `npm ci` on the intended build machine; do not transfer `node_modules/`, Python or compiled NDI binaries between Windows and macOS.

| Target | Light | Full |
| --- | --- | --- |
| Windows | `npm run build:win:light` | `npm run build:win:full` |
| Apple Silicon Mac | `npm run build:mac:light:arm` | `npm run build:mac:full:arm` |
| Intel Mac | `npm run build:mac:light:x64` | `npm run build:mac:full:x64` |

For Intel Mac, run the matching input check before the selected build:

```bash
node scripts/verify-mac-build-inputs.cjs --arch=x64 --variant=light
```

Use `--variant=full` for Full. The check requires matching x64 Electron, Python, NDI and FFmpeg inputs on the Mac. The cleaned Mac Full/Light configurations let the existing command choose the architecture; hardcoded target architecture overrides were removed. These commands build separate ARM64 and Intel installers; this project does not supply a verified universal-Mac build workflow.

The existing Update and standalone Timer build commands remain available. Keep the release marked Unreleased until the installers you intend to distribute have passed their native installation and feature checks.

## 9. What has and has not been verified

The current source test report distinguishes this archive's checks from your earlier successful Mac run. Your previously posted logs established native PDF rendering and `small.en` startup on your Mac. This archive was assembled and its automated desktop tests run on Linux.

Before distributing a new DMG, test the installed app: registration/activation, first-time Whisper setup and cancellation, microphone transcription, PDF import/restart/delete, and NDI output. Check the signed application and notarized installer on the Mac. Those native results are not inferred from a passing source workflow.

No GitHub commit, push, release upload, Vercel deployment, registration request or email was performed when preparing this source archive.
