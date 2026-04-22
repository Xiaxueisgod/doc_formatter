#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"
export PYINSTALLER_CONFIG_DIR="$PWD/.pyinstaller-cache"

python3 -m pip install -r requirements.txt
python3 -m PyInstaller --clean --onefile --console --name word_formatter --distpath dist --workpath build --specpath . word_formatter.py

echo
echo "Build complete: $PWD/dist/word_formatter"
