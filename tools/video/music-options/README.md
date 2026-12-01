# Music options for the 1.7 demo video

User (on sample-1.7b): "הכל טוב חוץ מהמוזיקה, שלח דוגמאות למוזיקה בנפרד ואני אחליט. מוזיקה קצבית".
Earlier: "פחות דיגיטלית, יותר קצב"; 1.6: less bass. Four rhythmic ~20 s options, all self-made
(numpy synthesis, nothing downloaded), MP3 192k, -16 LUFS, true peak about -2 dBFS, fade in/out.

| File | Style | BPM |
|---|---|---|
| option-1.mp3 | acoustic pop: 16th steel-guitar strums, claps on 2 & 4, tight kick, tambourine, plucked hook | 118 |
| option-2.mp3 | funk: wah-style muted guitar chops, light pluck/slap bass, 16th hats + open hat, snare ghosts | 108 |
| option-3.mp3 | corporate stomp: driving piano 8ths, stomps + claps, builds bar by bar, snare build, final hit | 122 |
| option-4.mp3 | Latin / afro-pop: congas (tumbao), 16th shaker, son clave, syncopated marimba riff, picked guitar | 110 |

    ./build.sh                                  # all four -> ../build/music-options/ + analysis
    python3 option2.py ../build/option-2.mp3     # one option

- `common.py` - instruments (Karplus-Strong strings, additive piano/marimba/congas, noise-based
  claps/hats/shakers/stomps), the mixer (room reverb, high-pass + low shelf so the bass stays
  light) and the master (glue, limiter, -16 LUFS, MP3 encode, checked with ffmpeg ebur128).
- `analyze.py` - "listening" by numbers: loudness, true peak, spectrum per band, tempo, beat strength.

Option 3 was chosen (user: "3"). `full3.py` is option 3 generated to the full video's length,
with soft ticks on the clicks; `../build.sh full` uses it. The other options' scripts are kept for
the next version's choice.
