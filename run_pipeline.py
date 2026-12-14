"""
FULL CIRCOS PIPELINE (A to Z)
=============================

  1. main.py                -> Circos input files + circos.conf in OUTPUT_DIR
  2. Circos (Perl)          -> circos.svg / circos.png in OUTPUT_DIR
  3. circos_postprocess.py  -> circos_final.svg (background, opacity, labels, titles)
  4. Inkscape               -> circos_final.pdf (cropped to the drawing)

OUTPUT_DIR is the one set at the top of main.py.

Usage (from this folder, with the 'circos' conda environment):
    python run_pipeline.py
Options:
    --skip-main         reuse the files already in OUTPUT_DIR (steps 2-4 only)
    --output-dir DIR    use DIR instead of main.py's OUTPUT_DIR (with --skip-main)
"""

import argparse
import os
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
PERL = r"C:\Strawberry\perl\bin\perl.exe"
CIRCOS = r"C:\Circos_project\circos-0.69-10\bin\circos"
INKSCAPE = r"C:\Program Files\Inkscape\bin\inkscape.com"


def run(cmd, cwd):
    print("\n>>>", " ".join(str(c) for c in cmd))
    # UTF-8 for the child processes too (main.py prints emoji; the Windows console defaults to cp1252)
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    subprocess.run([str(c) for c in cmd], cwd=str(cwd), check=True, env=env)


def main():
    sys.stdout.reconfigure(encoding="utf-8", line_buffering=True)
    ap = argparse.ArgumentParser()
    ap.add_argument("--skip-main", action="store_true")
    ap.add_argument("--output-dir")
    args = ap.parse_args()

    sys.path.insert(0, str(HERE))
    if args.output_dir:
        out_dir = Path(args.output_dir)
    else:
        import main as circos_main  # only reads the settings; the pipeline itself runs below
        out_dir = Path(circos_main.OUTPUT_DIR)

    print("=== STEP 1: Circos input files (main.py) ===")
    if args.skip_main:
        print("skipped")
    else:
        run([sys.executable, HERE / "main.py"], HERE)

    print("\n=== STEP 2: Circos rendering ===")
    run([PERL, CIRCOS, "-conf", "circos.conf"], out_dir)

    print("\n=== STEP 3: Post-processing ===")
    from circos_postprocess import postprocess
    final_svg = postprocess(out_dir)

    print("\n=== STEP 4: PDF export ===")
    final_pdf = final_svg.with_suffix(".pdf")
    run([INKSCAPE, final_svg.name, "--export-type=pdf", "--export-area-drawing",
         f"--export-filename={final_pdf.name}"], out_dir)

    print(f"\n✅ Done: {final_pdf}")


if __name__ == "__main__":
    main()
