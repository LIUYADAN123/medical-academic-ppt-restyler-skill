#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Audit an existing PPTX as a Golden Sample. Read-only; never edits input."""
from __future__ import annotations
import argparse, json, hashlib, os, re, subprocess, shutil, zipfile
from pathlib import Path
from collections import Counter
from pptx import Presentation
from pptx.oxml.ns import qn

EMU_PER_CM=360000

def walk(shapes):
    for sh in shapes:
        yield sh
        try:
            if str(sh.shape_type).startswith('GROUP'):
                yield from walk(sh.shapes)
        except Exception: pass

def safe_rgb(node):
    if node is None: return None
    for tag in ('a:srgbClr','a:schemeClr','a:sysClr'):
        x=node.find(qn(tag))
        if x is not None:
            return x.get('val') if tag=='a:srgbClr' else f"{tag[2:]}:{x.get('val')}"
    return None

def fill_info(sh):
    try:
        sp=sh._element.spPr
        sf=sp.find(qn('a:solidFill'))
        if sf is not None: return safe_rgb(sf)
        gf=sp.find(qn('a:gradFill'))
        if gf is not None:
            stops=[]
            for gs in gf.findall('.//'+qn('a:gs')):
                stops.append(safe_rgb(gs))
            return {'gradient':stops}
    except Exception: pass
    return None

def line_info(sh):
    try:
        ln=sh._element.spPr.find(qn('a:ln'))
        if ln is None:return None
        return safe_rgb(ln.find(qn('a:solidFill')))
    except Exception:return None

def text_info(sh):
    if not sh.has_text_frame:return None
    txt=sh.text_frame.text
    if not txt.strip():return None
    runs=[]
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            col=None
            try:
                c=r.font.color
                if c and c.type is not None: col=str(c.rgb) if c.rgb else str(c.theme_color)
            except Exception:pass
            runs.append({'text':r.text,'font':r.font.name,'size_pt':round(r.font.size.pt,2) if r.font.size else None,'bold':r.font.bold,'color':col})
    return {'text':txt,'runs':runs}

def kind(sh):
    s=str(sh.shape_type)
    if 'TEXT_BOX' in s:return 'text_box'
    if 'PICTURE' in s:return 'picture'
    if 'TABLE' in s:return 'table'
    if 'AUTO_SHAPE' in s:return 'auto_shape'
    if 'GROUP' in s:return 'group'
    if 'LINE' in s or 'CONNECTOR' in s:return 'line_or_connector'
    return 'other'

def sha(b):return hashlib.sha256(b).hexdigest()

def audit(pptx_path, outdir):
    p=Path(pptx_path).resolve(); out=Path(outdir).resolve();out.mkdir(parents=True,exist_ok=True)
    prs=Presentation(str(p)); W=prs.slide_width/EMU_PER_CM;H=prs.slide_height/EMU_PER_CM
    fills=Counter(); lines=Counter(); run_colors=Counter(); fonts=Counter(); sizes=Counter(); bold=Counter(); total=Counter()
    slides=[]
    for si,sl in enumerate(prs.slides,1):
        els=[]; title_candidates=[];sc=Counter();imgs=[];tables=[]
        for sh in walk(sl.shapes):
            k=kind(sh);sc[k]+=1;total[k]+=1
            item={'kind':k,'name':sh.name,'x_cm':round(sh.left/EMU_PER_CM,3),'y_cm':round(sh.top/EMU_PER_CM,3),'w_cm':round(sh.width/EMU_PER_CM,3),'h_cm':round(sh.height/EMU_PER_CM,3),'rotation':getattr(sh,'rotation',0),'fill':fill_info(sh),'line':line_info(sh)}
            if item['fill']:
                vals=item['fill'] if isinstance(item['fill'],list) else ([item['fill']['gradient']] if isinstance(item['fill'],dict) else [item['fill']])
                for v in vals:
                    if isinstance(v,list):
                        for c in v:
                            if c:fills[c]+=1
                    elif v:fills[v]+=1
            if item['line']:lines[item['line']]+=1
            ti=text_info(sh)
            if ti:
                item['text']=ti['text']
                item['runs']=ti['runs']
                sizes_here=[]
                for r in ti['runs']:
                    if r['font']:fonts[r['font']]+=1
                    if r['size_pt'] is not None:sizes[r['size_pt']]+=1;sizes_here.append(r['size_pt'])
                    bold[str(r['bold'])]+=1
                    if r['color']:run_colors[r['color']]+=1
                if item['y_cm']<3.0 and sizes_here:
                    title_candidates.append((max(sizes_here),ti['text'].splitlines()[0]))
            if k=='picture':
                try:
                    blob=sh.image.blob
                    item['image']={'sha256':sha(blob),'ext':sh.image.ext,'size_bytes':len(blob),'width_px':sh.image.size[0],'height_px':sh.image.size[1]}
                    imgs.append(item['image'])
                except Exception: pass
            if k=='table':
                matrix=[]
                try:
                    for row in sh.table.rows:
                        cr=[]
                        for cell in row.cells:
                            cell_fill=None
                            try:
                                sf=cell._tc.tcPr.find(qn('a:solidFill'))
                                cell_fill=safe_rgb(sf)
                            except Exception: pass
                            cr.append({'text':cell.text,'fill':cell_fill})
                        matrix.append(cr)
                except Exception:pass
                item['table_cells']=matrix;tables.append(matrix)
            els.append(item)
        title=sorted(title_candidates,key=lambda x:x[0],reverse=True)[0][1] if title_candidates else ''
        texts=[e.get('text','') for e in els if e.get('text')]
        slides.append({'slide':si,'title':title,'shape_counts':dict(sc),'images':imgs,'tables':tables,'text_blocks':texts,'elements':els})
    report={'file':str(p),'sha256':sha(p.read_bytes()),'slide_count':len(prs.slides),'slide_width_cm':round(W,3),'slide_height_cm':round(H,3),'aspect_ratio':round(W/H,6),'shape_totals':dict(total),'fill_colors':fills,'line_colors':lines,'run_colors':run_colors,'font_names':fonts,'font_sizes_pt':sizes,'bold_counts':bold,'slides':slides}
    # convert counters to JSON-safe dicts
    for k in ['fill_colors','line_colors','run_colors','font_names','font_sizes_pt','bold_counts']:
        report[k]=dict(report[k])
    (out/'golden-sample-audit.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
    lines_md=[f'# PPTX Audit: {p.name}','',f"- SHA256: `{report['sha256']}`",f"- Slides: {report['slide_count']}",f"- Size: {W:.2f} × {H:.2f} cm (aspect {W/H:.4f})",f"- Shape totals: `{dict(total)}`",'', '## Color frequencies','']
    lines_md += [f'- `{c}`: {n}' for c,n in fills.most_common()]
    lines_md += ['', '## Fonts and sizes','',f"Fonts: `{dict(fonts)}`",f"Bold counts: `{dict(bold)}`",'','## Per-slide summary','']
    for s in slides:
        lines_md.append(f"### {s['slide']:02d}. {s['title']}")
        lines_md.append(f"- Objects: `{s['shape_counts']}`; images={len(s['images'])}; tables={len(s['tables'])}; text blocks={len(s['text_blocks'])}")
        lines_md.append('- Text: ' + ' | '.join(t.replace('\n',' / ')[:75] for t in s['text_blocks'][:8]))
        lines_md.append('')
    (out/'golden-sample-audit.md').write_text('\n'.join(lines_md),encoding='utf-8')
    print(f"AUDIT OK: {len(prs.slides)} slides, {W:.2f}x{H:.2f}cm -> {out}")
    return report

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument('pptx');ap.add_argument('--outdir',required=True)
    a=ap.parse_args();audit(a.pptx,a.outdir)
if __name__=='__main__':main()
