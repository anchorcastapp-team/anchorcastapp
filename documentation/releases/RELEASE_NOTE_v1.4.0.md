## AnchorCast v1.4.0 — Security & Bug Fix Release
### 🔒 Security Hardening + 🐞 macOS Fixes
This release combines a full security audit of the v1.3.0 codebase with two macOS-specific bug fixes discovered during testing. No new features.

**If you run AnchorCast with the Remote Control enabled or on a shared network, this update is strongly recommended.**

---

### 🚨 Critical Fixes
- **Settings API exposed credentials** — `GET /api/settings` returned stored API keys (Claude, Deepgram, Genius) and all remote control PINs to any device on the same Wi-Fi with no authentication. Sensitive fields are now stripped for non-local callers
- **Settings API open to writes** — Any LAN device could overwrite all app settings (including changing PINs or API keys) via `POST /api/settings` with no authentication. Now protected
- **External URL injection** — The `open-external` IPC handler accepted any URL scheme, allowing a malicious payload to launch `file://`, `ms-msdt://`, or other system protocol handlers. Now restricted to `https:`, `http:`, and `mailto:` only

### ⚠️ High Severity Fixes
- **Same-origin policy was disabled** — Both the main window and projection window had `webSecurity: false`, disabling the browser's cross-origin protections. Removed from both windows; local media files continue to load via the `media://` protocol
- **Arbitrary file read via `media://`** — The custom media protocol had no path restriction and would serve any file on the filesystem. Now restricted to the AnchorCast data directory and app assets
- **Remote PINs stored in plaintext** — PINs were saved as plain text in `settings.json` and compared with simple string equality. Now hashed with PBKDF2 (SHA-256, 100k iterations, unique salt per PIN) and compared in constant time. Existing PINs migrate automatically on next save — no action needed
- **Presentation import command injection** — `import-presentation` passed a caller-supplied file path into a PowerShell command string with insufficient escaping. File path is now resolved, validated, and passed as a positional argument — never interpolated into a command string

### 🛡️ Medium Severity Fixes
- **Projection control API unauthenticated** — `POST /api/control` (which drives the live projection display) required no token or PIN. Any device on the local network could project arbitrary content mid-service. Now protected
- **Whisper server reinforcement endpoint unauthenticated** — Any local process could inject arbitrary text into the Whisper AI context window, biasing live transcription output. The Whisper server now requires a per-run shared secret on every request
- **Whisper server memory exhaustion** — The `/transcribe` endpoint had no payload size limit and no lock timeout. Now enforces a 10 MB cap and 30-second timeout
- **XSS in live transcript display** — Whisper interim transcript text was rendered directly into `innerHTML`. Fixed
- **XSS in service replay timeline** — Archived service payload data (verse refs, song titles, transcript text) rendered unescaped. Fixed
- **XSS in HTML renderer pages** — Six renderer HTML files had user-derived strings injected raw into `innerHTML`. All patched with `escH()` escaping
- **Song lyric sanitizer bypassable** — The projection HTML sanitizer missed unquoted event handlers, `style=url(javascript:...)`, and backtick-quoted attributes. Hardened to cover all cases

### 📋 Other Security Fixes
- Remote session token moved from `localStorage` to `sessionStorage` — clears when the browser tab is closed
- NSIS installer scripts now use `GetTempFileName` — prevents TOCTOU race on predictable temp paths
- VC++ fallback download now verified with SHA-256 before execution
- Content-Security-Policy headers added to all Express HTTP responses
- `"asar": true` explicitly set in all six electron-builder configs
- Electron upgraded from v31 (EOL) to v33

### 🐞 Bug Fixes
- **macOS: Black screen on relaunch** — Closing AnchorCast with Cmd+Q then reopening from the Dock showed a blank dark window instead of loading the app. The renderer HTTP server was being shut down on quit but macOS kept the process alive in the Dock — so when re-opened, the main window loaded against a dead server port and silently stayed black. The `activate` handler now restarts the renderer server automatically before creating windows if the port is no longer active. Force-quitting Electron to work around this is no longer necessary
- **macOS: "Could not check for updates — HTTP 404"** — The update checker was requesting `latest-mac-arm64-mac.yml` (with a double `-mac` suffix) instead of `latest-mac-arm64.yml`, which does not exist on GitHub Releases. Corrected to match the filenames electron-builder actually publishes

---

### 📦 Downloads
| Platform | Variant | Description |
|----------|---------|-------------|
| Windows | **Full** | Includes Python + Whisper model (~600 MB) — ready to use offline immediately |
| Windows | **Light** | Includes Python only (~50 MB) — downloads Whisper model on first use |
| macOS Apple Silicon | **Full** | For M1/M2/M3 Macs with model bundled |
| macOS Apple Silicon | **Light** | For M1/M2/M3 Macs, downloads model on first use |
| macOS Intel | **Full** | For Intel Macs with model bundled |
| macOS Intel | **Light** | For Intel Macs, downloads model on first use |

> **Upgrading from v1.3.0?** Your data, settings, Whisper models, songs, transcripts, and schedules are fully preserved. Remote control PINs will be re-hashed automatically on first settings save — you do not need to re-enter them.

> **Upgrading from v1.2.0 or earlier?** See the [v1.3.0 release notes](https://github.com/anchorcastapp-team/anchorcastapp/releases/tag/v1.3.0) for full migration details first.

[![Download anchorcastapp](https://a.fsdn.com/con/app/sf-download-button)](https://sourceforge.net/projects/anchorcastapp/files/v1.4.0/)
