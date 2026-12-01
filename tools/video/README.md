# CalGraphSync demo video - tools

The tools that make the "what's new" demo video for each version (CLAUDE.md, versions rule).
Kept in git: the scripts, the fonts and this file. Not kept: every output (recordings, music,
videos) - it all goes to `tools/video/build/`, which is git-ignored.

Vertical 1080x1920, 30 fps, for phones. The site's screen sits in a laptop frame on the brand
gradient (#1b2631 / #4fb8d0); a virtual camera glides and zooms to each action; Hebrew captions;
self-made music. Users/editors only - the recording logs in as an EDITOR, never an administrator.

## Requirements

- Node 22.18 or newer (runs `record/env.ts` directly, without a build step).
- Python 3 with `numpy` and `Pillow` built with raqm (Hebrew right-to-left text):
  `pip3 install numpy pillow` (on a Mac, `brew install libraqm` first so Pillow finds raqm).
- ffmpeg on the PATH (`brew install ffmpeg` on a Mac), or set `FFMPEG=/path/to/ffmpeg`.
- Playwright with a browser. Playwright is not a project dependency; install it once, e.g.
  `npm i -g playwright && npx playwright install chromium`. It is also found through
  `PLAYWRIGHT_DIR` (a `node_modules` folder that holds it). Without Playwright's own Chromium the
  installed Google Chrome is used; `CHROME_PATH=/path/to/chrome` forces one.
- The site built: `npm run build:sharepoint` in the repo root (the recording serves
  `sharepoint/calendar.html` through `scripts/fakeSharePoint.js`).
- Optional: a colour emoji font for the closing notices (Noto Color Emoji on Linux, Apple Color
  Emoji on a Mac are found by themselves; `EMOJI_FONT=/path` for another one).

On the user's Mac, prefix the PATH first: `export PATH=~/.local/node/bin:$PATH`.

## One command

From the repo root:

    tools/video/build.sh sample     # one scene ("גרף תעסוקה")  -> tools/video/build/sample.mp4     ~2.5 min
    tools/video/build.sh full       # the full version video    -> tools/video/build/demo-full.mp4  ~8 min

Each run starts a fresh temporary environment, records, stops and deletes the environment
(data and logins), then composes, makes the music and renders.

## Steps (folders)

| Step | File | What it does |
|---|---|---|
| environment | `record/env.ts` | `start`: fresh data folder in `build/env-data`, served by the repo's `scripts/fakeSharePoint.js` on a free port with the current `sharepoint/calendar.html`; seeds מסגרות, spaces, stays (approved + drafts ב' of "חטיבה 7" and ג' of "חטיבה 8"), events; an administrator and an editor whose passwords are generated at run time inside a browser page and kept only in `build/env.json` (mode 600). `stop`: kills the server, deletes the data and the logins. Reseed before every recording (a recording saves changes). |
| browser | `record/browser.mjs` | Finds Playwright and starts the browser (see requirements). |
| record | `record/record.mjs <scene>`, `record/full.mjs` | Playwright at 1280x800, DPR 2, page clock 12.01 of the sample year. Saves frames + `timeline.json` with named keys (frame, cursor, element rectangles) to `build/rec-<scene>/` or `build/rec-full/`. Frames only where the screen changes; the cursor is drawn later. `full.mjs` records all the features in one session (keys `s1.*`..`s6.*`). |
| compose | `compose/occupancy.py`, `compose/full.py` | The timing: which frame when, camera keys (zoom + focus, from the recorded rectangles), cursor path, clicks, captions (with highlighted words), title cards, outro with the two notices. Writes `build/spec-<scene>.json`. |
| music | `music/music.py`, `music-options/full3.py` | numpy only, nothing downloaded. `music.py`: the sample's guitar/marimba track. `full3.py`: option 3 (the user's choice, "3") - piano + stomps/claps, 122 BPM - generated to the video's length, with soft ticks on the clicks. The four options: `music-options/` (its README). |
| render | `render/render.py`, `render/render_full.py` | Pillow + raqm, pipes frames to ffmpeg (x264 CRF 18, AAC). `--frames 30,300` writes check PNGs to `build/check/` instead of a video. `render/look.py` holds the look (fonts, laptop, cursor, caption card, header). |

Step by step (from `tools/video/`), e.g. the full video:

    node record/env.ts stop; node record/env.ts start
    node record/full.mjs
    node record/env.ts stop
    python3 compose/full.py
    python3 music-options/full3.py build/spec-full.json build/music-full.mp3
    python3 render/render_full.py build/spec-full.json build/demo-full.mp4 --music build/music-full.wav

`record/explore.mjs steps.js prefix` is a helper for trying out steps on the running environment
(screenshots to `build/`).

## A new version's video

`record/full.mjs` and `compose/full.py` hold the 1.7 features. For a new version, replace their
sections (one recorded section + one composed section with its title card per feature), update the
seed data in `record/env.ts` if needed, and keep the music one continuous track (`full3.py` takes
the spec's `end` and `clicks`). Show the user short samples first (CLAUDE.md).

## Fonts and logo

`assets/`: Heebo and Rubik (Google Fonts, SIL Open Font License 1.1 - `Heebo-OFL.txt`,
`Rubik-OFL.txt`) and the site's logo icon.

## Never

The trial folder or its logins; reading `sharepoint/calendar.html`'s source; changing project
files from these scripts; passwords in any file outside `build/env.json`.
