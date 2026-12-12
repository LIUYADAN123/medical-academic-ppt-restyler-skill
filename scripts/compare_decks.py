#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Compare source and restyled PPTX. Structural QA only; not visual approval."""
import argparse,json,hashlib
from pathlib import Path
from collections import Counter
from pptx import Presentation
from pptx.oxml.ns import qn
EMU=360000

def walk(shapes):
 for s in shapes:
  yield s
  try:
   if str(s.shape_type).startswith('GROUP'):yield from walk(s.shapes)
  except:pass

def get_text(slide):
 out=[]
 for s in walk(slide.shapes):
  if s.has_text_frame:
   t=s.text_frame.text.strip()
   if t:out.append(t)
  if getattr(s,'has_table',False):
   for row in s.table.rows:out.append(' | '.join(c.text for c in row.cells))
 return out

def img_hashes(slide):
 out=[]
 for s in walk(slide.shapes):
  if str(s.shape_type).startswith('PICTURE'):
   try:out.append(hashlib.sha256(s.image.blob).hexdigest())
   except:pass
 return out

def counts(slide):
 c=Counter()
 for s in walk(slide.shapes):c[str(s.shape_type)]+=1
 return dict(c)

def colors(pptx):
 import zipfile,re
 out=Counter()
 with zipfile.ZipFile(pptx) as z:
  for n in z.namelist():
   if n.startswith('ppt/slides/') and n.endswith('.xml'):
    t=z.read(n).decode('utf-8','ignore')
    out.update(re.findall(r'<a:srgbClr val="([0-9A-Fa-f]{6})"',t))
 return out

def main():
 ap=argparse.ArgumentParser();ap.add_argument('source');ap.add_argument('result');ap.add_argument('--out',default='comparison-report.json');ap.add_argument('--allow-added-text',action='store_true');ap.add_argument('--profile',default=None,help='style-profile JSON; flags result colors outside palette');a=ap.parse_args()
 s=Presentation(a.source);r=Presentation(a.result)
 ss=list(s.slides);rr=list(r.slides);issues=[];rows=[]
 source_sha=hashlib.sha256(Path(a.source).read_bytes()).hexdigest(); result_sha=hashlib.sha256(Path(a.result).read_bytes()).hexdigest()
 if source_sha==result_sha: issues.append({'gate':'transform_noop','severity':'REVIEW','message':'Source and result are byte-for-byte identical; no visible transformation was applied.'})
 if len(ss)!=len(rr):issues.append({'gate':'slide_count','severity':'FAIL','source':len(ss),'result':len(rr)})
 if (s.slide_width,s.slide_height)!=(r.slide_width,r.slide_height):issues.append({'gate':'slide_dimensions','severity':'FAIL','source_cm':[s.slide_width/EMU,s.slide_height/EMU],'result_cm':[r.slide_width/EMU,r.slide_height/EMU]})
 for i,(x,y) in enumerate(zip(ss,rr),1):
  tx,ty=get_text(x),get_text(y);same=tx==ty
  ihx,ihy=img_hashes(x),img_hashes(y)
  miss=[h for h in ihx if h not in ihy]
  sx,sy=counts(x),counts(y)
  rows.append({'slide':i,'ordered_text_equal':same,'source_text_blocks':len(tx),'result_text_blocks':len(ty),'source_shape_counts':sx,'result_shape_counts':sy,'source_images':len(ihx),'result_images':len(ihy),'missing_source_image_hashes':miss})
  if not same and not a.allow_added_text:issues.append({'gate':'ordered_text','severity':'FAIL','slide':i,'source_first':tx[:5],'result_first':ty[:5]})
  if miss:issues.append({'gate':'source_images','severity':'FAIL','slide':i,'missing_count':len(miss)})
 cs,cr=colors(a.source),colors(a.result)
 allowed=None;off_palette={}
 if a.profile:
  prof=json.loads(Path(a.profile).read_text(encoding='utf-8'));allowed=set(prof.get('palette',{}).get('allowed',[]));off_palette={k:v for k,v in cr.items() if k not in allowed}
  if off_palette: issues.append({'gate':'target_palette','severity':'FAIL','off_palette_colors':off_palette})
 report={'source':str(Path(a.source).resolve()),'result':str(Path(a.result).resolve()),'source_sha256':source_sha,'result_sha256':result_sha,'source_slide_count':len(ss),'result_slide_count':len(rr),'source_page_cm':[s.slide_width/EMU,s.slide_height/EMU],'result_page_cm':[r.slide_width/EMU,r.slide_height/EMU],'source_colors':dict(cs),'result_colors':dict(cr),'new_colors_not_in_source':{k:v for k,v in cr.items() if k not in cs},'target_palette_allowed_count':len(allowed) if allowed is not None else None,'off_target_palette_colors':off_palette,'issues':issues,'slides':rows,'structural_status':'FAIL' if issues else 'PASS','visual_status':'NOT_EVALUATED','note':'This script checks structure/content/assets only. A PASS is not visual-template acceptance.'}
 Path(a.out).write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
 print('STRUCTURAL',report['structural_status'],'slides',len(ss),'->',len(rr),'issues',len(issues),'no_op',source_sha==result_sha,'off_palette',len(off_palette),'report',a.out)
if __name__=='__main__':main()
