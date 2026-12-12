# -*- coding: utf-8 -*-
"""Stage 4 — real browser QA of the HTML preview.

Uses the installed Microsoft Edge (headless) to:
  * screenshot every slide page at its true pixel size  -> html_render/slide_NN.png
  * dump the DOM after the embedded QA script ran, which measures real layout
    boxes (getBoundingClientRect) and reports out-of-bounds / text-overflow /
    text-collision issues into #qa-report
Aggregates html_qa_report.json. Geometric estimates are never used — this is
the actual browser layout engine speaking.
"""
import json
import os
import re
import subprocess

EDGE_CANDIDATES = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]


def find_edge():
    for p in EDGE_CANDIDATES:
        if os.path.exists(p):
            return p
    return "msedge"


def qa_slide(edge, html_path, png_path, w_px, h_px):
    cmd = [edge, "--headless", "--disable-gpu", "--hide-scrollbars",
           "--force-device-scale-factor=1",
           f"--window-size={w_px},{h_px}",
           f"--screenshot={png_path}",
           "--virtual-time-budget=4000",
           "file:///" + html_path.replace("\\", "/")]
    subprocess.run(cmd, capture_output=True, timeout=120)
    cmd2 = [edge, "--headless", "--disable-gpu",
            f"--window-size={w_px},{h_px}",
            "--virtual-time-budget=4000",
            "--dump-dom",
            "file:///" + html_path.replace("\\", "/")]
    r = subprocess.run(cmd2, capture_output=True, text=True, encoding="utf-8",
                       errors="replace", timeout=120)
    m = re.search(r'<pre id="qa-report"[^>]*>(.*?)</pre>', r.stdout or "", re.S)
    if not m:
        return {"issues": [{"type": "qa_script_missing"}], "elements": 0}
    try:
        return json.loads(m.group(1))
    except Exception:
        return {"issues": [{"type": "qa_report_unparseable"}], "elements": 0}


def qa_deck(html_dir, deck_w_cm, deck_h_cm, out_json, px_per_cm=37.795):
    edge = find_edge()
    w_px = int(deck_w_cm * px_per_cm)
    h_px = int(deck_h_cm * px_per_cm)
    pages = sorted(p for p in os.listdir(html_dir)
                   if re.match(r"slide_\d+\.html$", p))
    report = {"pages": [], "w_px": w_px, "h_px": h_px, "engine": "edge-headless"}
    total_issues = 0
    for p in pages:
        html_path = os.path.join(html_dir, p)
        png = os.path.join(html_dir, "html_render", p.replace(".html", ".png"))
        os.makedirs(os.path.dirname(png), exist_ok=True)
        res = qa_slide(edge, html_path, png, w_px, h_px)
        res["page"] = p
        report["pages"].append(res)
        n = len(res.get("issues", []))
        total_issues += n
        print(f"  {p}: {res.get('elements', '?')} els, {n} issues")
    report["total_issues"] = total_issues
    report["status"] = "PASS" if total_issues == 0 else "REVIEW"
    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    print(f"HTML QA: {total_issues} issues across {len(pages)} pages -> {out_json}")
    return report


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("html_dir")
    ap.add_argument("--deck-w", type=float, required=True)
    ap.add_argument("--deck-h", type=float, required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    qa_deck(a.html_dir, a.deck_w, a.deck_h, a.out)


if __name__ == "__main__":
    main()
