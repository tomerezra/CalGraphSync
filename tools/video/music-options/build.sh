#!/bin/sh
# Rebuild the four music options into ../build/music-options/ and print the analysis. ~25 s.
set -e
cd "$(dirname "$0")"
OUT=../build/music-options
mkdir -p "$OUT"
for i in 1 2 3 4; do python3 option$i.py "$OUT/option-$i.mp3" && rm -f "$OUT/option-$i.wav"; done
python3 analyze.py "$OUT/option-1.mp3" "$OUT/option-2.mp3" "$OUT/option-3.mp3" "$OUT/option-4.mp3"
