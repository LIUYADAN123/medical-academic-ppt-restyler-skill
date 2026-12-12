# -*- coding: utf-8 -*-
"""HTML-first pipeline orchestrator (v2).

python run_pipeline.py INPUT.pptx --outdir OUT_DIR [--skip-render] [--no-html]

Stages (each deck is processed independently; decks are never merged):
  1 extract        source PPTX -> source_manifest.json + media/   (read-only)
  2 plan           semantic analysis -> slide_model.json          (layout archetypes)
  3 html           slide_model -> per-slide HTML + preview.html
  4 qa_html        real browser (Edge headless): screenshots + DOM overflow/
                   collision audit -> html_qa_report.json + html_render/*.png
  5 pptx           slide_model -> final.pptx (native editable objects)
  6 qa_content     content/geometry/assets/editability/palette gates
  7 compare        compare_decks.py structural report
  8 qa_office      PowerPoint COM render -> render/*.png + contact_sheet.png
Source file is never modified. Exit code 1 when a mandatory gate fails.
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
V2 = os.path.join(HERE, "v2")
PROFILE = os.path.abspath(os.path.join(HERE, "..", "assets", "theme",
                                       "style-profile.v2.json"))
SKILL_ROOT = os.path.abspath(os.path.join(HERE, ".."))
sys.path.insert(0, HERE)

PY = sys.executable


def run(module, *args, check=True):
    cmd = [PY, "-m", module] + [str(x) for x in args]
    env = dict(os.environ)
    env["PYTHONPATH"] = HERE
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                       errors="replace", env=env, cwd=HERE)
    out = (r.stdout or "") + (r.stderr or "")
    for ln in out.strip().splitlines()[-8:]:
        print("   ", ln)
    if check and r.returncode != 0:
        raise RuntimeError(f"{module} exited {r.returncode}")
    return out, r.returncode


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
        sys.stderr.reconfigure(encoding="utf-8", errors="backslashreplace")
    except Exception:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--skip-render", action="store_true",
                    help="skip PowerPoint render QA (stage 8)")
    ap.add_argument("--no-html", action="store_true",
                    help="skip browser QA screenshots (stage 4)")
    a = ap.parse_args()
    src = os.path.abspath(a.src)
    d = os.path.abspath(a.outdir)
    os.makedirs(d, exist_ok=True)
    t0 = time.time()
    print(f"== Pipeline: {os.path.basename(src)} -> {d}")

    # 1 extract
    print("[1/8] extract")
    run("v2.extract", src, "--outdir", d)

    # 2 plan
    print("[2/8] semantic plan")
    run("v2.semantics", src, "--outdir", d)

    # 3 html
    print("[3/8] HTML preview")
    run("v2.render_html", os.path.join(d, "slide_model.json"),
        "--outdir", os.path.join(d, "html"))

    # 4 browser QA
    if not a.no_html:
        print("[4/8] browser QA (Edge headless)")
        with open(os.path.join(d, "source_manifest.json"), encoding="utf-8") as f:
            deck = json.load(f)
        run("v2.qa_html", os.path.join(d, "html"),
            "--deck-w", deck["width_cm"], "--deck-h", deck["height_cm"],
            "--out", os.path.join(d, "html_qa_report.json"), check=False)

    # 5 native PPTX
    print("[5/8] native PPTX render")
    run("v2.render_pptx", os.path.join(d, "slide_model.json"),
        "--out", os.path.join(d, "final.pptx"))

    # 6 content QA
    print("[6/8] content/structure QA")
    _, rc = run("v2.qa_content", os.path.join(d, "source_manifest.json"),
                os.path.join(d, "final.pptx"), "--profile", PROFILE,
                "--out", os.path.join(d, "qa_content_report.json"), check=False)

    # 7 compare_decks
    print("[7/8] structural comparison")
    _, rc_cmp = run("v2.compare_decks", src, os.path.join(d, "final.pptx"),
                    "--allow-added-text", "--profile", PROFILE,
                    "--out", os.path.join(d, "comparison-report.json"),
                    check=False)

    # 8 office render QA
    if not a.skip_render:
        print("[8/8] PowerPoint render QA")
        run("v2.qa_office", os.path.join(d, "final.pptx"),
            "--outdir", os.path.join(d, "render"), check=False)

    # summary
    summary = {"deck": os.path.basename(src), "outdir": d,
               "elapsed_s": round(time.time() - t0, 1)}
    for name in ("html_qa_report.json", "qa_content_report.json",
                 "comparison-report.json"):
        p = os.path.join(d, name)
        if os.path.exists(p):
            with open(p, encoding="utf-8") as f:
                rep = json.load(f)
            summary[name] = rep.get("status", rep.get("structural_status"))
    with open(os.path.join(d, "pipeline_summary.json"), "w",
              encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=1)
    print("SUMMARY:", json.dumps(summary, ensure_ascii=False))
    gate_fail = rc != 0
    if gate_fail:
        print("RESULT: FAIL (qa_content gate) — see qa_content_report.json")
        sys.exit(1)
    print("RESULT: structural gates done — visual review of renders still required")


if __name__ == "__main__":
    main()
