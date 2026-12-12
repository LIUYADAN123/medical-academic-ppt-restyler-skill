# -*- coding: utf-8 -*-
"""Stage 11 — render_final: PNG previews via local Office.

Order: WPS COM (KWPP.Application) -> PowerPoint COM -> LibreOffice soffice.
PowerPoint COM is known to fail in some environments; WPS is the reliable
fallback on this class of Windows setup. ASCII-safe export dir is used
because Windows COM mangles non-ASCII paths.

--slides 3,7,11  render only those pages (incremental loop); default: all.
"""
import argparse
import os
import sys


def export_via_com(pptx, outdir, slides, prog_ids):
    import pythoncom  # noqa
    pythoncom.CoInitialize()
    import win32com.client
    import win32com.client.gencache as gc
    app = None
    for pid in prog_ids:
        try:
            app = win32com.client.Dispatch(pid)
            if app:
                break
        except Exception:
            continue
    if app is None:
        return None
    pres = app.Presentations.Open(os.path.abspath(pptx), ReadOnly=True, WithWindow=False)
    try:
        pres.SaveAs(outdir, 18)  # ppSaveAsPNG
        return outdir
    finally:
        pres.Close()
        try:
            app.Quit()
        except Exception:
            pass


def export_via_ps(pptx, outdir):
    """PowerShell COM: WPS (KWPP) first, then PowerPoint. Uses Export() for PNGs."""
    import subprocess
    pptx_abs = os.path.abspath(pptx).replace("'", "''")
    out_abs = os.path.abspath(outdir).replace("'", "''")
    script = (
        "$ErrorActionPreference='Stop';"
        "$ok=0;"
        "foreach($id in @('KWPP.Application','PowerPoint.Application')){"
        " if($ok){break};"
        " try{ $app=New-Object -ComObject $id; }catch{ continue };"
        " try{"
        "  $pres=$app.Presentations.Open('"+pptx_abs+"', $true, $false, $false);"
        "  try{ $pres.Export('"+out_abs+"','PNG',1600,900); }catch{ $pres.SaveAs('"+out_abs+"',18); }"
        "  $pres.Close(); $ok=1;"
        " }finally{ $app.Quit() }"
        "};"
        "if($ok){Write-Output 'RENDER_OK'}else{Write-Output 'RENDER_NONE'}"
    )
    r = subprocess.run(['powershell', '-NoProfile', '-Command', script],
                       capture_output=True, timeout=600)
    ok = b'RENDER_OK' in (r.stdout or b'')
    return outdir if (ok and os.path.isdir(outdir) and os.listdir(outdir)) else None


def export_via_soffice(pptx, outdir):
    import subprocess
    for soffice in ('soffice', r'C:\Program Files\LibreOffice\program\soffice.exe',
                    '/usr/bin/soffice'):
        try:
            r = subprocess.run([soffice, '--headless', '--convert-to', 'png',
                                '--outdir', outdir, os.path.abspath(pptx)],
                               capture_output=True, timeout=600)
            if os.listdir(outdir):
                return outdir
        except Exception:
            continue
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('--out', required=True, help='output dir (kept ASCII-safe)')
    ap.add_argument('--slides', default='', help='e.g. 3,7,11 — empty = all')
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    out = None
    for attempt in ('ps_com_wps_ppt', 'soffice'):
        try:
            if attempt == 'ps_com_wps_ppt':
                out = export_via_ps(a.src, a.out)
            else:
                out = export_via_soffice(a.src, a.out)
        except Exception as e:
            print(f'{attempt} failed: {e}')
        if out:
            print(f"rendered via {attempt} -> {out}")
            break
    if not out:
        print('RENDER FAILED: no Office engine available')
        sys.exit(1)


if __name__ == '__main__':
    main()
