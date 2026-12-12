# -*- coding: utf-8 -*-
"""Stage 7 — render the FINAL PPTX with a real Office engine and build the
contact sheet.

Uses local PowerPoint (COM automation through `powershell -NoProfile
-Command`, a normal invocation — no execution-policy override) to export
every slide as PNG, then assembles a contact sheet with PIL. The PPTX is
opened read-only (WithWindow:=False) and never saved.
"""
import json
import os
import subprocess

PS_TEMPLATE = (
    "$ErrorActionPreference = 'Stop';"
    "$pp = New-Object -ComObject PowerPoint.Application;"
    "try {{"
    "  $pres = $pp.Presentations.Open('{src}', $true, $false, $false);"
    "  $n = $pres.Slides.Count;"
    "  for ($i = 1; $i -le $n; $i++) {{"
    "    $pres.Slides.Item($i).Export('{out}\\slide_' + $i.ToString('00') + '.png', 'PNG', {w}, {h})"
    "  }};"
    "  $pres.Close();"
    "  Write-Output ('EXPORTED ' + $n + ' slides')"
    "}} finally {{ $pp.Quit() }}"
)


def render_pptx_pngs(pptx_path, out_dir, w_px=1600):
    src = os.path.abspath(pptx_path).replace("\\", "/")
    out = os.path.abspath(out_dir)
    os.makedirs(out, exist_ok=True)
    h_px = int(w_px * 9 / 16)
    cmd = PS_TEMPLATE.format(src=src, out=out, w=w_px, h=h_px)
    r = subprocess.run(["powershell", "-NoProfile", "-Command", cmd],
                       capture_output=True, text=True, timeout=300)
    if "EXPORTED" not in (r.stdout or ""):
        raise RuntimeError(f"PowerPoint export failed: {(r.stdout or '')[:400]} "
                           f"{(r.stderr or '')[:400]}")
    pngs = sorted(p for p in os.listdir(out_dir)
                  if p.endswith(".png") and p != "contact_sheet.png"
                  and p.startswith("slide_"))
    return [os.path.join(out_dir, p) for p in pngs]


def contact_sheet(pngs, out_path, cols=4, cell_w=420, pad=12):
    from PIL import Image
    if not pngs:
        return None
    imgs = []
    for p in pngs:
        im = Image.open(p)
        ratio = cell_w / im.width
        imgs.append(im.resize((cell_w, int(im.height * ratio))))
    cw, ch = imgs[0].size
    rows = (len(imgs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * cw + pad * (cols + 1),
                              rows * ch + pad * (rows + 1)), "#333333")
    for i, im in enumerate(imgs):
        r, c = divmod(i, cols)
        sheet.paste(im, (pad + c * (cw + pad), pad + r * (ch + pad)))
    sheet.save(out_path)
    return out_path


def qa_office(pptx_path, out_dir, w_px=1600):
    pngs = render_pptx_pngs(pptx_path, out_dir, w_px)
    sheet = contact_sheet(pngs, os.path.join(out_dir, "contact_sheet.png"))
    return {"slides": len(pngs), "contact_sheet": sheet, "engine": "powerpoint-com"}


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--width", type=int, default=1600)
    a = ap.parse_args()
    res = qa_office(a.pptx, a.outdir, a.width)
    print("OFFICE RENDER:", json.dumps(res, ensure_ascii=False))


if __name__ == "__main__":
    main()
