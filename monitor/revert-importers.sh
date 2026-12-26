#!/usr/bin/env bash
# Undo the batched importers in one command. See monitor/revert-importers.md.
set -euo pipefail

cd "$(dirname "$0")/.."

git revert --no-edit aa739b27 4fde1c4f 389175ca
git push origin main

echo "reverted: pull/wa_import.py, pull/fte_import.py and pull/import_brand.py are back to ce01ebcb"
echo "next: run kfg-pull by hand with force on, then check the seven tables and seven snapshots hash as before"
