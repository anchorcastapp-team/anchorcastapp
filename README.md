# ⚓ AnchorCast v1.9.0
### *Free & Open-Source AI Church Presentation Software*

**Upcoming release — v1.9.0 is not yet published.** It consolidates the registration, macOS Whisper setup, Scripture waiting-state and presentation/PDF fixes developed under the unreleased v1.8.2 label. See the [v1.9.0 release notes](RELEASE_NOTE_v1.9.0.md) and [release preparation guide](V1.9.0_RELEASE_UPDATE_README.md).

**Recording duration correction:** MP3 inspection now counts decoded audio samples, resolving the duration mismatch that could reject a full recording as an invalid trim. Run `npm run test:audio` for the audio regression checks; current verification results are recorded in `COMPLETE_PROJECT_TEST_RESULTS.json`.

**v1.8.0:** reusable intro/closing voiceovers, original instrumental background, non-destructive finished MP3 exports, and the preceding detection/recorder/timer improvements. See [archived release notes](documentation/releases/RELEASE_NOTE_v1.8.0.md) and the [current build guide](GITHUB_UPDATE_GUIDE.md). Optional OpenAI voice generation uses your API account and may incur provider charges; prepared clips and imported narration can be reused offline.


**Maintainers updating the GitHub repository:** start with [GITHUB_UPDATE_GUIDE.md](GITHUB_UPDATE_GUIDE.md). This is the complete source for the upcoming v1.9.0 desktop application and website. The registration service and admin dashboard are maintained in their separate repositories. Preserve your configured public `src/registration-service.json` before replacing files. Native Python/model/NDI build inputs remain on your build machine. This clean source package retires old patch installers, patch manifests and historical test reports; released notes are kept under [documentation/releases/](documentation/releases/README.md). The [cleanup report](documentation/maintenance/CLEANUP_REPORT.md) lists every retired or relocated file and the validation limits.

<p align="center">
  <a href="https://github.com/anchorcastapp-team/anchorcastapp/stargazers">
    <img src="https://img.shields.io/github/stars/anchorcastapp-team/anchorcastapp?style=for-the-badge" />
  </a>
  <a href="https://github.com/anchorcastapp-team/anchorcastapp/releases">
    <img src="https://img.shields.io/github/v/release/anchorcastapp-team/anchorcastapp?style=for-the-badge&label=version" />
  </a>
  <a href="https://github.com/anchorcastapp-team/anchorcastapp/blob/main/LICENSE">
    <img src="https://img.shields.io/github/license/anchorcastapp-team/anchorcastapp?style=for-the-badge" />
  </a>
  <a href="https://github.com/anchorcastapp-team/anchorcastapp/issues">
    <img src="https://img.shields.io/github/issues/anchorcastapp-team/anchorcastapp?style=for-the-badge" />
  </a>
  <a href="https://www.anchorcastapp.com">
    <img src="https://img.shields.io/badge/website-anchorcastapp.com-blue?style=for-the-badge" />
  </a>
</p>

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
👉 **[GitHub Releases](https://github.com/anchorcastapp-team/anchorcastapp/releases)** — published versions and build variants; v1.9.0 installers will appear after release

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
- **KJV bundled** by default; import any translation (NKJV, NIV, ESV, NLT, NASB, ASV) via JSON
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
| Open Settings | `Ctrl+,` |
| Help | `F1` |
| Developer Tools | `F12` / `Ctrl+Shift+I` |

---

## 🔨 Build

Follow [GITHUB_UPDATE_GUIDE.md](GITHUB_UPDATE_GUIDE.md) to import the working public registration configuration, retain platform-specific runtime files, clean obsolete files from an existing checkout and run the source checks before building.

### Windows
```bash
npm run build:win:full     # Full installer — Python + Whisper model bundled
npm run build:win:light    # Light installer — Python bundled, model downloads on first use
```

### macOS
```bash
# Apple Silicon (M1/M2/M3)
npm run build:mac:full:arm
npm run build:mac:light:arm

# Intel
npm run build:mac:full:x64
npm run build:mac:light:x64
```

### Auto-Update packages (publish to GitHub)
```bash
GH_TOKEN=your_token npm run build:update:win
GH_TOKEN=your_token npm run build:update:mac   # runs arm64 + x64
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
