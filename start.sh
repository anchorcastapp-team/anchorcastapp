#!/usr/bin/env bash
# AnchorCast — Quick Start Script
# Run this once after unzipping: bash start.sh

set -e
cd -- "$(dirname -- "$0")"

echo ""
echo "  AnchorCast — AI Church Presentation"
echo "  ─────────────────────────────────"
echo ""

# Check Node.js
if ! command -v node &> /dev/null; then
  echo "  ✗ Node.js not found."
  echo "  Please install Node.js 24 from https://nodejs.org"
  echo "  Then run this script again."
  exit 1
fi

ANCHORCAST_NODE_MAJOR=$(node -p "Number(process.versions.node.split('.')[0])")
if [ "$ANCHORCAST_NODE_MAJOR" -lt 24 ]; then
  echo "  ✗ Node.js version $ANCHORCAST_NODE_MAJOR detected. Use Node.js 24 or later."
  echo "  Please update at https://nodejs.org"
  exit 1
fi

echo "  ✓ Node.js $(node -v) detected"
echo ""

# Install dependencies
if [ ! -d "node_modules" ]; then
  echo "  Installing dependencies (first run only, may take 1-2 minutes)..."
  npm ci
  echo "  ✓ Dependencies installed"
else
  echo "  ✓ Dependencies already installed"
fi

echo ""
echo "  Launching AnchorCast..."
echo ""
npm start
