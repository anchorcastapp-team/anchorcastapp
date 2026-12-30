# Commit and build AnchorCast v1.9.1

The ZIP contains an `anchorcastapp` source folder. Its root contains `package.json`, `src`, `scripts`, `assets`, `data` and `.github`. The GitHub repository is [anchorcastapp-team/anchorcastapp](https://github.com/anchorcastapp-team/anchorcastapp). The source snapshot uses commit `34029c3d469dd9561d3a92d3ad33e9a140285a23` and the matching clean v1.9.0 project. See [source provenance](SOURCE_PROVENANCE.json) for the restored files.

## 1. Prepare a working copy

Use a clean checkout or a new branch. Keep your existing working builds and native files. Use a separate folder for each OS and architecture to avoid mixing Windows binaries, Intel libraries and Apple Silicon libraries.

```sh
git clone https://github.com/anchorcastapp-team/anchorcastapp.git anchorcastapp-191
cd anchorcastapp-191
git switch -c fix/bible-import-1.9.1
```

If using an existing clone, check `git status` and preserve any local edits first. Extract the ZIP **outside** the clone. Copy the **contents** of the extracted `anchorcastapp` folder into the checkout. Merge folders without mirroring or deleting unrelated files. Include hidden files such as `.github`, `.gitignore` and `.gitattributes`. The checkout should have a single project root.

The following examples assume the extracted source and the checkout are sibling folders. Run only the command for your platform from inside the checkout.

**Windows PowerShell**

```powershell
robocopy ..\anchorcastapp . /E /XD .git node_modules dist python models /XF vc_redist.x64.exe
if ($LASTEXITCODE -ge 8) { throw "Source copy failed" }
```

**macOS**

```sh
rsync -a --exclude='.git/' --exclude='node_modules/' --exclude='dist/' --exclude='python/' --exclude='models/' ../anchorcastapp/ ./
```

The source includes the public HTTPS registration endpoint and verification key from the repository. If your local copy has a newer public configuration or a different build seed, preserve it separately and review the changes before copying. Private service keys, mail credentials, certificates, signing passwords and user content belong outside the repository.

The ZIP includes the original KJV file at `data/kjv.json`. The ignore rules exclude other local data. Keep only the intended public KJV in the release checkout. Electron Builder can package files from the working tree even if Git ignores them. Keep additional licensed translations in the user profile.

## 2. Verify the source

Use Node.js 24 and install the locked dependencies separately on each machine. The normal installation downloads the platform’s Electron and FFmpeg binaries. Use `npm ci --ignore-scripts` only for a source-only check with separately installed FFmpeg and ffprobe.

```sh
npm ci
npm run verify:source
node scripts/verify-registration-service.cjs
npm run verify:presentations
npm run verify:pdf
npm run test:bible
npm test
```

The registration check validates the public configuration locally. It sends no email. The default suite includes the Bible tests and the update metadata checks. Some media tests also use ffprobe. Run the optional desktop PDF smoke test on a machine with a graphical session.

```sh
npx --no-install electron scripts/smoke-pdf-renderer-electron.cjs
npm start
```

If a source manifest fails, review the named difference against the ZIP. The PDF bundle is included under `assets/pdfjs`. If those resources were omitted during a manual copy, restore that folder or regenerate it with `node scripts/prepare-pdf-renderer.cjs` after installing the locked dependencies. Repeat verification.

## 3. Review and commit

The released v1.9.0 source notes have moved to `documentation/releases/`. Copying a new project over an existing checkout can leave prior root files in place. Run `npm run clean:legacy` to preview eligible old copies. If the list matches what you intend to retire, `npm run clean:legacy -- --apply` backs up matching unmodified files outside the checkout before removing them. Modified files stay in place.

The upstream repository also tracked a Windows-only `ndi-addon/build` directory. Ignore rules do not untrack existing Git entries. Avoid committing compiler output from a local rebuild. If you choose to remove generated binaries from version control, review `git ls-files ndi-addon/build` first and use `git rm -r --cached --ignore-unmatch ndi-addon/build` in the checkout. This keeps local files. Rebuild the addon separately on each platform as described below.

Use Git for this update so that hidden workflows and all PDF resources are included. Review the staged changes before committing.

```sh
git status --short
git add -A
git diff --cached --stat
git diff --cached --name-only
git ls-files src/renderer/js/bible-import.js data/kjv.json assets/pdfjs/ANCHORCAST_PDF_BUNDLE.json .github/workflows
git commit -m "Release AnchorCast v1.9.1 with reliable Bible JSON imports"
git push -u origin fix/bible-import-1.9.1
```

Review any unfamiliar changes before running the commit and push commands. Creating this branch does not publish installers. The source workflow runs on pull requests, pushes to main and manual dispatch.

## 4. Prepare platform inputs

| Build input | Windows x64 | macOS arm64 or x64 |
| --- | --- | --- |
| Electron and FFmpeg | Run `npm ci` on Windows | Run `npm ci` under the target Node architecture |
| Python with faster-whisper and ctranslate2 | Restore `python/python.exe` and the rest of your portable runtime | Restore the matching relocatable runtime in `python/` with `bin/python3` or `bin/python3.12` |
| Full speech model | Restore the complete `models/models--Systran--faster-whisper-small.en` cache | Same model folder, including references, snapshots and blobs |
| Native NDI output | `ndi_sender.node` and `Processing.NDI.Lib.x64.dll` | `ndi_sender.node` and `libndi.dylib` for the target architecture |
| Visual C++ redistributable | Restore `vc_redist.x64.exe` at the root for an offline installer | Not applicable |

The platform runtimes, model cache, proprietary SDKs, generated native modules and signing identities stay on the build machines. Use the matching inputs from your successful v1.9.0 builds. Full includes the local model. Light uses the in-app model download. A build can finish with missing optional resources, so check the packaged result before describing it as offline-ready.

## 5. Build on Windows x64

For NDI, restore the working Windows pair under `ndi-addon/build/Release/`. To rebuild it, install the NDI 6 SDK, Visual Studio C++ build tools and node-gyp. Run `cmd.exe /d /c ndi-addon\build-ndi.bat` from the project root. The helper installs the locked addon dependency and targets the project’s Electron version.

```powershell
.\python\python.exe -c "import faster_whisper, ctranslate2"
npm run build:win:full
npm run build:win:light
npm run build:win:update -- --publish never
```

Keep `latest.yml` from the **Update** build alongside `AnchorCastUpdate_v1.9.1.exe`. Inspect the version and path before uploading. Full and Light can also produce metadata in the same output directory.

## 6. Build on macOS

Use the matching architecture for Node, Electron, FFmpeg, Python and NDI. Confirm the environment with `node -p "process.platform + '/' + process.arch"`. Install Xcode Command Line Tools and the NDI SDK for Apple when rebuilding NDI. If the correct addon and library are already available, the first command in each block can be omitted.

**Apple Silicon**

```sh
bash ndi-addon/build-ndi.sh --arch=arm64
node scripts/verify-mac-build-inputs.cjs --arch=arm64 --variant=light
npm run build:mac:light:arm
node scripts/verify-mac-build-inputs.cjs --arch=arm64 --variant=full
npm run build:mac:full:arm
npm run build:mac:update:arm -- --publish never
```

**Intel**

```sh
bash ndi-addon/build-ndi.sh --arch=x64
node scripts/verify-mac-build-inputs.cjs --arch=x64 --variant=light
npm run build:mac:light:x64
node scripts/verify-mac-build-inputs.cjs --arch=x64 --variant=full
npm run build:mac:full:x64
npm run build:mac:update:x64 -- --publish never
```

The existing shortcut `npm run build:mac` builds the Apple Silicon Full and Light editions only. Use the explicit Intel commands above in the Intel environment.

## 7. Inspect release outputs

The standard output folder is `dist/`. Keep each target’s files separately until you have checked them.

| Target | Setup installers | Update package and metadata |
| --- | --- | --- |
| Windows x64 | `AnchorCastSetup_v1.9.1_full.exe`, `AnchorCastSetup_v1.9.1_light.exe` | `AnchorCastUpdate_v1.9.1.exe`, `latest.yml` |
| Apple Silicon | `AnchorCast_v1.9.1_full_arm64.dmg`, `AnchorCast_v1.9.1_light_arm64.dmg` | `AnchorCastUpdate_v1.9.1_arm64.dmg`, `latest-arm64-mac.yml` |
| Intel Mac | `AnchorCast_v1.9.1_full_x64.dmg`, `AnchorCast_v1.9.1_light_x64.dmg` | `AnchorCastUpdate_v1.9.1_x64.dmg`, `latest-x64-mac.yml` |

The Mac Full targets also produce ZIP archives. Match each update file to the final signed package. If stapling changes an artifact, verify any checksums distributed with that artifact against the final bytes. Use your existing signing and notarization setup. The manual **Notarize Existing macOS DMG** workflow processes a signed DMG already present in the selected GitHub release and replaces that asset after validation. Its v1.9.1 defaults target the Apple Silicon update. Select each other filename explicitly.

Finish the [native release checklist](V1.9.1_RELEASE_UPDATE_README.md) before publishing. Use [the user-facing notes](RELEASE_NOTE_v1.9.1.md) for the release description.
