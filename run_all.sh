#!/usr/bin/env bash
# รันทั้ง pipeline (macOS/Linux/Git Bash)  ->  bash run_all.sh
set -e; cd "$(dirname "$0")"
for s in 01_clean 02_analysis 03_build_dashboard 04_data_dictionary 05_slides 06_user_manual 07_quick_guide; do echo "== $s"; python -I "src/$s.py"; done
