# Evidence sample — ClawHunt #2745

Script-generated 16:9 presentation master proof for the member-space brand deck task.
This is a capability sample, not the final delivery: it shows the exact pipeline
(script generation + read-back validation + per-layout screenshots) that the full
16-layout master, .potx, and 5-page guide will use.

## What to check

- `sample-master.pptx` — 12 slides, 13.333×7.5 in (16:9), 12-color theme palette
  (slide 2), 12 named layout demos, one **native editable chart** (slide 6,
  double-click to edit data), one styled table (slide 7). All demo content fictional.
- `slide-01.png` … `slide-12.png` — per-layout screenshots rendered from the .pptx.
- `build_sample.py` — the generator. Re-run: `pip install python-pptx && python3 build_sample.py`

## Validation output (actual run)

```
size_bytes=50291
slides=12
slide_size_in=13.333x7.500
native_charts=1 tables=1 theme_colors=12
VALIDATION PASS
```

File size 50 KB, far under the 20 MB budget. Final delivery extends this to all
16 named layouts, adds the .potx template and 5-page usage guide, and validates
every acceptance item the same way before submission.
