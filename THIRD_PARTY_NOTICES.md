# Third-Party Notices

## Bundled: Lucide icons (assets/icons/)

- Source: https://lucide.dev (fetched via Iconify API: https://api.iconify.design)
- License: ISC License — https://github.com/lucide-icons/lucide/blob/main/LICENSE
- Files: pre-rendered PNG/SVG variants (`name-color.png`, `name-FFFFFF-bold.png`,
  `badge-name-base.png`) used as an offline cache; new icons are fetched from the
  Iconify API at runtime only on cache miss.
- Lucide ISC license text: Permission to use, copy, modify, and/or distribute this
  software for any purpose with or without fee is hereby granted, provided that the
  above copyright notice and this permission notice appear in all copies.

## Runtime-only (not bundled)

- Iconify API — used at runtime to fetch lucide SVG sources on cache miss (legacy
  v1 icon stage only; the v2 pipeline does not fetch anything). No code or assets
  bundled.
- Microsoft Edge (headless) — local layout engine for HTML preview screenshots and
  DOM overflow/collision QA in the v2 pipeline. Not bundled.
- Microsoft PowerPoint (COM automation via PowerShell) — local renderer for final
  PPTX slide export and contact sheets. Not bundled; the PPTX is opened read-only
  and never saved by the pipeline.
- WPS Office / LibreOffice — alternative renderers not used by the v2 pipeline.

## Inspired-by acknowledgments (no code or assets copied)

The following installed Claude Code skills informed design decisions; none of
their code, prompts, or assets are redistributed in this skill:

- clay-style-ppt-skill (Nic186186/clay-style-ppt-skill, MIT) — the "soft 3D clay"
  badge visual idea (gradient sphere + highlight + inner shade + rim). The SVG
  composition in `scripts/common.py` was written from scratch for this skill.
- ppt-template-extractor (SongYouAI/ppt-template-extractor, no license stated) —
  methodology reference for template extraction in the original project phase.
- slide-design-mastery (proterg, no license stated) — general design principles.
- theme-seminar (orientpine/honeypot, no license stated) — mood-palette concept.
- ppt-master (hugohe3/ppt-master, MIT) and pptx-visual-assets /
  presentation-studio (kwhi6693-web, AGPL-3.0) — evaluated as candidate tooling;
  not used in the final pipeline (the AGPL license additionally makes bundling
  inadvisable). All pipeline scripts here originate from the in-house
  `D:\大创\_scripts` workflow.
- deck-craft, keyword-icons (MIT), transparent-icons, paper-search-pro — reviewed
  and excluded (not on the restyling path; see tests audit table).
