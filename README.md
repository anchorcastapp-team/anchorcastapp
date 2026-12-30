# ⚓ AnchorCast v1.9.1
### *Free & Open-Source AI Church Presentation Software*

<!-- SourceForge recognition: image links only; no JavaScript required. -->
<p align="center">
  <strong>Recognized on SourceForge</strong>
</p>
<p align="center">
  <a href="https://sourceforge.net/projects/anchorcastapp/">
    <img src="https://sourceforge.net/cdn/syndication/badge_img/4094952/oss-users-love-us-white" alt="SourceForge Users Love Us badge for AnchorCast" width="125" />
  </a>
  &nbsp;&nbsp;
  <a href="https://sourceforge.net/projects/anchorcastapp/">
    <img src="https://sourceforge.net/cdn/syndication/badge_img/4094952/oss-rising-star-white?achievement=oss-rising-star" alt="SourceForge Rising Star badge for AnchorCast" width="125" />
  </a>
</p>
<!-- End SourceForge recognition. -->

<p align="center">
  <strong>AnchorCast listens to your preacher, detects Bible verses in real time, and displays them on your projection screen — automatically.</strong><br/>
  Songs · Scripture · Media · Timer · Transcription · NDI — all in one free app.
</p>

> 🆓 **Free forever. No subscription. No trial. No credit card.**

---

## What's new in v1.9.1

**Bible imports now finish with a visible result.** Bible Manager shows the translation code and verse count after a save. Invalid files and registration or storage errors produce a message you can act on. Both desktop import screens now accept the same supported JSON structures.

[Release notes](RELEASE_NOTE_v1.9.1.md) · [Changelog](CHANGELOG.md) · [GitHub and build guide](GITHUB_UPDATE_GUIDE.md) · [Release checklist](V1.9.1_RELEASE_UPDATE_README.md)

### Import a Bible translation

1. Open **Tools → Bible Manager** or **Settings → Preferences → Bible Versions → General**.
2. Check **Installed Translations** first. If a previous upload appeared stuck, it may already be listed. Select the translation and verify a verse before trying again.
3. Select a JSON file under **Upload New Translation**, drag it onto the upload area, or use **Custom Translation** to paste JSON. For a custom code, enter 1–10 letters (A–Z) or digits. The importer prompts before replacing a version listed as installed.
4. Check the saved count, select the translation in the main window and look up a familiar verse. Keep your source file. If the list could not refresh, reopen Bible Manager before retrying.

Use numeric book IDs from 1 to 66. AnchorCast supports a flat verse array and nested books, chapters and verses. These [flat](scripts/fixtures/bibles/ACFLAT.json) and [nested](scripts/fixtures/bibles/ACNEST.json) examples contain synthetic text for testing. Only import translations you have permission to use. Additional translations require registration.

---

## 🎬 Live Demos

### 🔥 AI Scripture Detection — verses appear the instant the preacher speaks them
![Scripture Detection](./assets/gifs/scripture-detection.gif)

### 🎵 Song Projection Workflow
![Song Projection](./assets/gifs/songs-projection.gif)

### ⏱ Countdown Timer — synced to projection, no lag
![Timer Sync](./assets/gifs/timer-sync.gif)

### 📱 Wi-Fi Remote Control — control from any phone or tablet
![Remote Control](./assets/gifs/remote-control.gif)

---

## ⚡ Quick Start

```bash
git clone https://github.com/anchorcastapp-team/anchorcastapp.git
cd anchorcastapp
npm ci
npm start
```

On Windows, double-click `start.bat`.

---

## 📥 Download

👉 **[anchorcastapp.com](https://www.anchorcastapp.com)** — Windows & macOS installers (Python + Whisper bundled, fully offline)  
👉 **[GitHub Releases](https://github.com/anchorcastapp-team/anchorcastapp/releases)** — published versions and build variants. The v1.9.1 source is prepared for the next release.

| Platform | Variant | Size | Description |
|----------|---------|------|-------------|
| Windows | **Full** | ~600 MB | Python + Whisper model bundled — works offline immediately |
| Windows | **Light** | ~200 MB | Python bundled — downloads Whisper model on first use |
| macOS Apple Silicon | **Full** | ~500 MB | For M1/M2/M3/M4 Macs, model bundled |
| macOS Apple Silicon | **Light** | ~150 MB | For M1/M2/M3/M4 Macs, downloads model on first use |
| macOS Intel | **Full** | ~500 MB | For Intel Macs, model bundled |
| macOS Intel | **Light** | ~150 MB | For Intel Macs, downloads model on first use |

---

## ✨ Features

### 🎙 AI Transcription & Scripture
- **Real-time sermon transcription** — local Whisper AI (offline) or Deepgram cloud (online)
- **Automatic Bible verse detection** — detects direct quotes and paraphrased references as the preacher speaks
- **AI context search** — find verses by topic, not just reference
- **Adaptive Memory** — learns speaker vocabulary, accents, and correction patterns over time
- **Detection Review** — approve, reject, or teach custom trigger phrases for future services

### 🎵 Worship Tools
- **Song Manager** — full library with lyrics editor, auto slide formatting, and Genius lyrics search
- **Import songs** — paste raw lyrics for instant AI formatting, or import from compatible song library files
- **Theme Designer** — custom fonts, colors, backgrounds, and logos; per-category themes for Scripture, Songs, and Presentations
- **Presentation Editor** — 1920×1080 canvas designer with text, images, shapes, and backgrounds
- **Service Schedule** — drag-and-drop planner to stage verses, songs, and media in order

### 📺 Projection System
- **Live preview + projection** — operator sees the next slide while the congregation sees the current one
- **Multi-monitor support** — drag the projection window to any connected screen or projector
- **NDI output** — send to OBS, vMix, or Wirecast for live streaming
- **MJPEG fallback** — for any browser-based streaming client
- **Logo, alerts, and live captions** — overlay layers managed independently of the main display

### 📱 Remote Control
- Access at `http://[your-ip]:8080/remote` from any phone or tablet on Wi-Fi
- Live projection preview, Scripture / Songs / Media / Slides mode tabs
- Prev / Next / Clear / Go Live — full control from anywhere in the building
- PIN authentication with role-based access (admin, scripture, songs, media, monitor)

### ⏱ Timer System
- **Countdown and count-up** modes with custom title, font, color, and position
- **Displayed on the projection screen** — fully synced, no lag
- **Flashes red** when time expires and shows a closing message to the speaker
- **Clock & date overlay** for pre-service display
- **Standalone AnchorCast Timer** — installs alongside the main app as a separate shortcut

### 📝 Sermon Intelligence
- **Live transcript** — auto-saved after every session
- **AI Sermon Notes** — generate structured notes (title, topic, summary, all main points, key verses, applications) from the transcript with one click
- **Sermon Intelligence** — AI title suggestions, keyword analysis, and structure insights
- **Service Archive** — searchable history of every service by title, speaker, or verse
- **Analytics Dashboard** — cross-service stats: most-used books, quoted verses, speaker patterns

### 🔒 Security & Reliability
- **Offline-first** — works entirely without internet using local AI and local Bible data
- **KJV bundled** with 31,102 verses. Import additional supported JSON translations from Bible Manager.
- **Hardened security** — settings API auth, PBKDF2 PIN hashing, media protocol path restriction, CSP headers (v1.4.0)
- **Role-based remote access** — PIN-protected operator controls, session tokens cleared on disconnect
- **NDI + MJPEG** — professional and fallback streaming options built in

---

## 💻 Desktop vs Web Mode

| Feature | Desktop | Web |
|---|---|---|
| Bible display + projection | ✅ | ✅ |
| Song management + Genius search | ✅ | ✅ |
| Theme designer | ✅ | ✅ |
| Presentation editor | ✅ | ✅ |
| Service schedule | ✅ | ✅ |
| Remote control | ✅ PIN + roles | ✅ open |
| NDI output | ✅ | ❌ |
| Local Whisper transcription | ✅ | ❌ |
| Deepgram cloud transcription | ✅ | ✅ |
| Countdown timer | ✅ | ❌ |
| PPTX import | ✅ | ❌ |
| Multi-display management | ✅ | ❌ |
| Full app backup / restore | ✅ | ❌ |

---

## ⌨ Keyboard Shortcuts

| Action | Shortcut |
|---|---|
| Toggle Go Live | `Ctrl+L` |
| Send Preview → Live | `Enter` |
| Next / Prev verse | `↓ / ↑` |
| Clear display | `Ctrl+Backspace` |
| Open Projection | `Ctrl+Shift+P` |
| Open Bible Manager | `Ctrl+B` on Windows or `Cmd+B` on Mac |
| Open Settings | `Ctrl+,` |
| Help | `F1` |
| Developer Tools | `F12` / `Ctrl+Shift+I` |

---

## 🔨 Build

Follow the [GitHub update and build guide](GITHUB_UPDATE_GUIDE.md) for native build inputs, architecture selection and signing. The source contains the public registration settings, KJV, the offline PDF.js bundle and the npm lockfile. Restore the matching local Python, model and NDI resources on each build machine.

After `npm ci`, check the source and run the regression tests.

```bash
npm run verify:source
node scripts/verify-registration-service.cjs
npm run verify:presentations
npm run verify:pdf
npm run test:bible
npm test
```

### Windows
```bash
npm run build:win:full     # Full installer — Python + Whisper model bundled
npm run build:win:light    # Light installer — Python bundled, model downloads on first use
```

### macOS
```bash
# Apple Silicon
npm run build:mac:full:arm
npm run build:mac:light:arm

# Intel
npm run build:mac:full:x64
npm run build:mac:light:x64
```

### Build update packages locally

Run the matching command on each target machine. These commands leave publication to your release process.

```bash
npm run build:win:update -- --publish never
npm run build:mac:update:arm -- --publish never
npm run build:mac:update:x64 -- --publish never
```

### Standalone Timer
```bash
npm run build:timer
```

> **Windows:** Preserve the compatible Windows `python/` runtime and compiled NDI inputs from your working build. Full bundles the complete speech-model cache; Light downloads the model through the app. Follow the current build guide for verification. The retained legacy setup files are not the in-app Whisper setup path.

> **macOS:** Use matching Electron, Python and NDI binaries for each target architecture. Run `scripts/verify-mac-build-inputs.cjs` with `--arch=arm64` or `--arch=x64` and the intended edition before building. Preserve your existing signing configuration and verify signing/notarization on the Mac before distribution.

---

## 🗂 Project Structure

```
src/
├── main.js                    # Electron main process — IPC, projection, timer, NDI
├── timer-main.js              # Standalone AnchorCast Timer entry point
├── preload.js                 # Electron IPC bridge (contextBridge)
└── renderer/
    ├── index.html             # Main operator dashboard
    ├── projection.html        # Projection output window
    ├── countdown-window.html  # Timer control window
    └── js/
        ├── app.js             # Main app logic and operator workflow
        ├── ai-detection.js    # Bible verse detection engine + Sermon Notes AI
        ├── bible-import.js    # Shared desktop JSON import and status handling
        ├── bible.js           # Bible database + n-gram indexes
        └── electron-shim.js   # Web-mode compatibility layer

server.js              # Express web server (web mode)
whisper_server.py      # Local Whisper AI transcription server
installer.nsh          # NSIS installer hooks (VC++, models, timer shortcut)
scripts/
├── after-pack.js      # electron-builder hook — restores Python permissions on Mac
├── notarize-mac.js    # macOS notarization helper
└── notarize-mac-cli.js  # Standalone CLI to notarize + staple DMGs after build
build/
└── entitlements.mac.plist  # macOS hardened runtime entitlements
ndi-addon/             # Native NDI SDK addon
assets/                # App icons, staged PDF.js resources, other app assets
documentation/releases/ # Archived release notes
```

---

## 📋 Requirements

- **Node.js** 24 for the supplied development and source-verification workflow
- **Electron** 33+ (desktop mode)
- **Compatible Python 3 runtime with Whisper packages** — needed for local Whisper transcription; the Full and Light installer configurations bundle a platform-specific runtime
- **NDI 6 SDK** — optional, for NDI output
- **Apple Developer ID signing credentials** — needed for the signed and notarized macOS release process; source checks can run without them

---

## 🌍 Open Source & Contributing

AnchorCast is MIT licensed and open to contributions from developers, designers, church media operators, and testers.

See [CONTRIBUTING.md](CONTRIBUTING.md) for full guidelines and [CHANGELOG.md](CHANGELOG.md) for the full version history.

```bash
git clone https://github.com/anchorcastapp-team/anchorcastapp.git
```

---

## ⚠️ Disclaimer

See [DISCLAIMER.md](DISCLAIMER.md) for important information regarding third-party services, AI accuracy, data privacy, and limitations of the software.

---

## ❤️ Mission

To give every church, regardless of size or budget, powerful, reliable, and free tools for worship and the Word.

---

*Built with love for churches everywhere. ✝*
