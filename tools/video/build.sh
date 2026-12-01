#!/usr/bin/env bash
# Builds a demo video end to end: temporary environment -> record -> compose -> music -> render ->
# clean up. Everything it writes goes to tools/video/build/ (git-ignored).
#   ./build.sh            # the sample scene "occupancy" -> build/sample.mp4        (~2.5 min)
#   ./build.sh sample     # the same
#   ./build.sh full       # the full version video     -> build/demo-full.mp4     (~8 min)
# Needs sharepoint/calendar.html built first (npm run build:sharepoint in the repo root).
set -euo pipefail
cd "$(dirname "$0")"
MODE=${1:-sample}
mkdir -p build
trap 'node record/env.ts stop >/dev/null' EXIT
node record/env.ts stop >/dev/null
node record/env.ts start            # fresh seeded data (a recording changes it, so always reseed)
case "$MODE" in
  sample)
    node record/record.mjs occupancy
    node record/env.ts stop
    python3 compose/occupancy.py                                        # build/spec-occupancy.json
    python3 music/music.py build/spec-occupancy.json build/music-occupancy.wav
    python3 render/render.py build/spec-occupancy.json build/sample.mp4 --music build/music-occupancy.wav
    ;;
  full)
    node record/full.mjs
    node record/env.ts stop
    python3 compose/full.py                                             # build/spec-full.json
    python3 music-options/full3.py build/spec-full.json build/music-full.mp3   # option 3, also .wav
    python3 render/render_full.py build/spec-full.json build/demo-full.mp4 --music build/music-full.wav
    ;;
  *) echo "usage: ./build.sh [sample|full]" >&2; exit 2 ;;
esac
