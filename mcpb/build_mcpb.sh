#!/usr/bin/env bash
# Build dist/ZWCAD-MCP_v<version>.mcpb with a bundled Windows x64 Python.
# Requires: python3 (with pip), node/npx, curl, unzip
set -euo pipefail

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
PYVER="${PYVER:-3.12.8}"
VER="$(python3 -c "import json;print(json.load(open('$ROOT/mcpb/manifest.json'))['version'])")"
WORK="$ROOT/build"
PKG="$WORK/zwcad"

rm -rf "$WORK"
mkdir -p "$PKG/runtime" "$PKG/server" "$ROOT/dist"

echo "[1/4] Windows Python $PYVER (NuGet)"
curl -fsSL -o "$WORK/python.nupkg" "https://www.nuget.org/api/v2/package/python/$PYVER"
unzip -q "$WORK/python.nupkg" 'tools/*' -d "$WORK/py"
cp -r "$WORK/py/tools/." "$PKG/runtime/"

echo "[2/4] dependencies (win_amd64 wheels)"
python3 -m pip install --quiet --no-compile \
  --target "$PKG/runtime/Lib/site-packages" \
  --platform win_amd64 --python-version "${PYVER%.*}" --implementation cp \
  --only-binary=:all: -r "$ROOT/requirements.txt"

echo "[3/4] server + manifest"
cp "$ROOT/zwcad_mcp_server.py" "$PKG/server/"
cp "$ROOT/mcpb/manifest.json" "$ROOT/mcpb/icon.png" "$PKG/"
find "$PKG" -name '__pycache__' -type d -prune -exec rm -rf {} +

echo "[4/4] pack"
npx -y @anthropic-ai/mcpb validate "$PKG/manifest.json"
npx -y @anthropic-ai/mcpb pack "$PKG" "$ROOT/dist/ZWCAD-MCP_v$VER.mcpb"
echo "done: dist/ZWCAD-MCP_v$VER.mcpb"
