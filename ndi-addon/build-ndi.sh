#!/bin/bash
# Build the NDI addon for this project's Electron runtime on macOS.
# Optional: --arch=arm64 or --arch=x64. Default: installed Electron's architecture.
# Optional: ANCHORCAST_NDI_SDK=/path/to/the/NDI/SDK
set -euo pipefail

fail() { printf 'ERROR: %s\n' "$*" >&2; exit 1; }

if [ "$(uname -s)" != "Darwin" ]; then
  fail 'This script builds the macOS addon. Use build-ndi.bat for Windows; a Linux SDK build is not configured here.'
fi

cd "$(cd "$(dirname "$0")" && pwd)"
TARGET_ARCH=''
for option in "$@"; do
  case "$option" in
    --arch=arm64) TARGET_ARCH=arm64 ;;
    --arch=x64) TARGET_ARCH=x64 ;;
    *) fail 'Usage: bash ndi-addon/build-ndi.sh [--arch=arm64|--arch=x64]' ;;
  esac
done

command -v node >/dev/null 2>&1 || fail 'Install Node.js and run npm ci in the AnchorCast project first.'
command -v npm >/dev/null 2>&1 || fail 'npm is required. Install Node.js and run npm ci in the project first.'
/usr/bin/xcode-select -p >/dev/null 2>&1 || fail 'Install Xcode Command Line Tools with xcode-select --install, then retry.'

ELECTRON_VER=$(node -p "require('../node_modules/electron/package.json').version") || fail 'Electron is missing. Run npm ci from the AnchorCast project root first.'
ELECTRON_BIN=$(node -p "require('../node_modules/electron')") || fail 'Electron is not installed completely. Run npm ci from the AnchorCast project root first.'
[ -x "$ELECTRON_BIN" ] || fail 'The installed Electron executable is missing or not executable. Reinstall project dependencies on this Mac.'
ELECTRON_ARCH=$(ELECTRON_RUN_AS_NODE=1 "$ELECTRON_BIN" -p 'process.arch') || fail 'The installed Electron executable cannot run on this Mac.'
case "$ELECTRON_ARCH" in
  arm64|x64) ;;
  *) fail "Unsupported Electron architecture: $ELECTRON_ARCH" ;;
esac
[ -n "$TARGET_ARCH" ] || TARGET_ARCH="$ELECTRON_ARCH"

export ANCHORCAST_NDI_SDK="${ANCHORCAST_NDI_SDK:-/Library/NDI SDK for Apple}"
[ -d "$ANCHORCAST_NDI_SDK" ] || fail "NDI SDK directory is missing: $ANCHORCAST_NDI_SDK"
ANCHORCAST_NDI_SDK=$(cd "$ANCHORCAST_NDI_SDK" && pwd -P)
NDI_LIBRARY="$ANCHORCAST_NDI_SDK/lib/macOS/libndi.dylib"
[ -f "$ANCHORCAST_NDI_SDK/include/Processing.NDI.Lib.h" ] || fail 'Install the NDI SDK for Apple, including its headers: https://ndi.video/for-developers/ndi-sdk/'
[ -f "$NDI_LIBRARY" ] || fail "NDI SDK library is missing: $NDI_LIBRARY"
MACH_ARCH="$TARGET_ARCH"
[ "$MACH_ARCH" != x64 ] || MACH_ARCH=x86_64
/usr/bin/lipo "$NDI_LIBRARY" -verify_arch "$MACH_ARCH" || fail "The NDI SDK library does not contain the $TARGET_ARCH architecture."

# Reuse an installed node-gyp, including the copy bundled with npm. Do not
# download a global tool or silently compile against system Node headers.
NPM_EXECUTABLE=$(command -v npm)
NODE_GYP_JS=$(node - "$NPM_EXECUTABLE" <<'NODE'
const fs = require('node:fs');
const path = require('node:path');
const candidates = [process.env.npm_config_node_gyp];
try { candidates.push(require.resolve('node-gyp/bin/node-gyp.js')); } catch (_) {}
try {
  const npmCli = fs.realpathSync(process.argv[2]);
  candidates.push(path.resolve(path.dirname(npmCli), '..', 'node_modules', 'node-gyp', 'bin', 'node-gyp.js'));
} catch (_) {}
const found = candidates.find(candidate => typeof candidate === 'string' && fs.existsSync(candidate));
if (found) process.stdout.write(found);
NODE
)
if [ -n "$NODE_GYP_JS" ]; then
  GYP_COMMAND=(node "$NODE_GYP_JS")
elif command -v node-gyp >/dev/null 2>&1; then
  GYP_COMMAND=("$(command -v node-gyp)")
else
  fail 'node-gyp was not found locally or in npm. Install a Node.js/npm distribution that includes node-gyp, or install node-gyp before retrying.'
fi

if [ -f package-lock.json ]; then
  npm ci --ignore-scripts --no-audit --no-fund
else
  npm install --ignore-scripts --no-audit --no-fund
fi

printf 'Building AnchorCast NDI for Electron %s (%s).\n' "$ELECTRON_VER" "$TARGET_ARCH"
"${GYP_COMMAND[@]}" rebuild --target="$ELECTRON_VER" --arch="$TARGET_ARCH" --dist-url=https://electronjs.org/headers

ADDON="$PWD/build/Release/ndi_sender.node"
BUNDLED_LIBRARY="$PWD/build/Release/libndi.dylib"
[ -f "$ADDON" ] || fail 'The build did not produce build/Release/ndi_sender.node.'
[ -f "$BUNDLED_LIBRARY" ] || fail 'The build did not copy libndi.dylib beside the addon.'

# Bind to the copy placed beside the addon, for development and packaged use.
# GYP also supplies @loader_path as an rpath for direct node-gyp builds.
NDI_INSTALL_NAME=$(/usr/bin/otool -D "$NDI_LIBRARY" | tail -n 1 | sed 's/^[[:space:]]*//')
[ -n "$NDI_INSTALL_NAME" ] || fail 'Could not inspect the NDI dylib install name.'
/usr/bin/install_name_tool -change "$NDI_INSTALL_NAME" '@loader_path/libndi.dylib' "$ADDON"
/usr/bin/lipo "$ADDON" -verify_arch "$MACH_ARCH"
/usr/bin/lipo "$BUNDLED_LIBRARY" -verify_arch "$MACH_ARCH"

if [ "$TARGET_ARCH" = "$ELECTRON_ARCH" ]; then
  ELECTRON_RUN_AS_NODE=1 "$ELECTRON_BIN" -e 'require(process.argv[1]); console.log("PASS NDI addon loads in the installed Electron runtime.");' "$ADDON"
else
  printf 'Built %s; verify loading with an Electron %s runtime before packaging.\n' "$TARGET_ARCH" "$TARGET_ARCH"
fi
printf 'Created %s and %s.\n' "$ADDON" "$BUNDLED_LIBRARY"
