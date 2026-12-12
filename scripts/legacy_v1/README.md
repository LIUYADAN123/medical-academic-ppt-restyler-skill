# Legacy v1 pipeline (deprecated, kept for reference)

These scripts implemented the v1 "recolor shapes in place" pipeline:
inspect -> manifest -> classify -> apply_theme -> fix_layout -> add_icons
-> validate -> html-preview-mirroring-final-pptx.

This approach is superseded by the v2 HTML-first semantic rebuild
(`scripts/v2/` + `scripts/run_pipeline.py`). Root causes are documented in
`diagnosis/root-cause-report.md`. Do not use these scripts for new work.
