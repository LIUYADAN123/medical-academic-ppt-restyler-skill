# -*- coding: utf-8 -*-
"""Orchestrator — run the whole restyling pipeline in one command.

python run_pipeline.py INPUT.pptx --outdir OUT_DIR [--remove-institution "A,B"]

Stages (each writes into OUT_DIR, backups kept, source never modified):
  inspect -> manifest -> classify -> apply_theme -> fix_layout -> add_icons
  -> validate_pptx (ordered text + style) -> build_html_preview -> validate_html
  -> render_final (optional --render)
Incremental: pass --from-stage NAME to skip already-validated early stages.
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable


def run(script, *args):
    cmd = [PY, os.path.join(HERE, script)] + [str(x) for x in args]
    print('>>', ' '.join(os.path.basename(x) if i == 1 and x.endswith('.py') else str(x)
                         for i, x in enumerate(cmd)))
    r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    out = (r.stdout or '') + (r.stderr or '')
    print('\n'.join('   ' + ln for ln in out.strip().splitlines()[-12:]))
    if r.returncode != 0:
        raise RuntimeError(f'{script} exited {r.returncode}')
    return out


def _console_safe():
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='backslashreplace')
        sys.stderr.reconfigure(encoding='utf-8', errors='backslashreplace')
    except Exception:
        pass


def main():
    _console_safe()
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('--outdir', required=True)
    ap.add_argument('--remove-institution', default='')
    ap.add_argument('--render', action='store_true', help='final PNG render at the end')
    ap.add_argument('--from-stage', default='inspect',
                    choices=['inspect', 'manifest', 'classify', 'theme', 'layout',
                             'icons', 'validate', 'preview'])
    a = ap.parse_args()
    src = os.path.abspath(a.src)
    d = os.path.abspath(a.outdir)
    os.makedirs(d, exist_ok=True)
    stages = ['inspect', 'manifest', 'classify', 'theme', 'layout', 'icons',
              'validate', 'preview'] + (['render'] if a.render else [])
    skip = True
    t0 = time.time()
    backup = os.path.join(d, '_backup_original.pptx')
    if not os.path.exists(backup):
        shutil.copy2(src, backup)
    for st in stages:
        if st == a.from_stage:
            skip = False
        if skip:
            continue
        if st == 'inspect':
            run('inspect_pptx.py', src, '--out', os.path.join(d, 'inspect.json'))
        elif st == 'manifest':
            run('build_manifest.py', src, '--out', os.path.join(d, 'manifest-src.json'), '--quiet')
        elif st == 'classify':
            run('classify_slides.py', os.path.join(d, 'manifest-src.json'))
        elif st == 'theme':
            run('apply_theme.py', src, os.path.join(d, 'themed.pptx'),
                '--remove-institution', a.remove_institution)
        elif st == 'layout':
            run('fix_layout.py', os.path.join(d, 'themed.pptx'), os.path.join(d, 'fixed.pptx'))
        elif st == 'icons':
            run('add_icons.py', os.path.join(d, 'fixed.pptx'), os.path.join(d, 'final.pptx'))
        elif st == 'validate':
            run('validate_pptx.py', os.path.join(d, 'final.pptx'), '--against', src,
                '--out', os.path.join(d, 'validate-report.json'))
        elif st == 'preview':
            run('build_manifest.py', os.path.join(d, 'final.pptx'),
                '--out', os.path.join(d, 'manifest-final.json'), '--quiet')
            run('build_html_preview.py', os.path.join(d, 'manifest-final.json'),
                '--out', os.path.join(d, 'preview.html'))
            run('validate_html.py', os.path.join(d, 'manifest-final.json'),
                '--out', os.path.join(d, 'validation.json'))
        elif st == 'render':
            run('render_final.py', os.path.join(d, 'final.pptx'),
                '--out', os.path.join(d, 'render'))
    print(f'DONE in {time.time()-t0:.0f}s -> {d}')


if __name__ == '__main__':
    main()
