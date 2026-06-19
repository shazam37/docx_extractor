#!/usr/bin/env python3
"""
DocX Sanitizer — cross-platform DOCX sanitization tool.

Run without arguments to open the GUI.
Run with --input / --output for headless CLI batch processing.

Usage examples
--------------
GUI (double-click or):
    python main.py

CLI – single file:
    python main.py -i report.docx -o ./sanitized/

CLI – folder of files:
    python main.py -i ./docs/ -o ./sanitized/ --logo pitchbook_logo.png

Build standalone executable (requires pip install pyinstaller):
    pyinstaller --onefile --windowed --name "DocX Sanitizer" main.py
"""
import argparse
import logging
import os
import sys
from pathlib import Path

logging.basicConfig(
    level=logging.WARNING,
    format="%(levelname)s %(name)s: %(message)s",
)


def run_gui() -> None:
    import tkinter as tk
    from gui.app import SanitizerApp

    root = tk.Tk()
    try:
        # On some Linux DEs the default icon is ugly; suppress silently on error
        root.tk.call('wm', 'iconphoto', root._w,
                     tk.PhotoImage(file=os.path.join(
                         os.path.dirname(__file__), 'icon.png')))
    except Exception:
        pass
    app = SanitizerApp(root)
    root.mainloop()


def run_cli(args: argparse.Namespace) -> None:
    from sanitizer.core import sanitize_document
    from sanitizer.image_processing import load_reference_logos

    in_path  = args.input
    out_dir  = args.output
    logo_path = args.logo or ''

    os.makedirs(out_dir, exist_ok=True)

    ref_hashes: set = set()
    if logo_path:
        if os.path.isfile(logo_path):
            ref_hashes = load_reference_logos([logo_path])
            print(f"Loaded reference logo: {logo_path}")
        else:
            print(f"Warning: logo file not found: {logo_path}", file=sys.stderr)

    if os.path.isfile(in_path):
        files = [Path(in_path)]
        in_base: Path | None = None
    elif os.path.isdir(in_path):
        in_base = Path(in_path)
        files = [
            p for p in in_base.rglob("*.docx")
            if not p.name.endswith("_Sanitized.docx")
        ]
    else:
        sys.exit(f"Error: input path not found: {in_path}")

    if not files:
        sys.exit("No .docx files found.")

    print(f"Processing {len(files)} file(s)…")
    ok = fail = 0

    for fpath in files:
        if in_base is not None:
            rel = fpath.relative_to(in_base)
            dest = Path(out_dir) / rel.parent / f"{fpath.stem}_Sanitized.docx"
            dest.parent.mkdir(parents=True, exist_ok=True)
        else:
            dest = Path(out_dir) / f"{fpath.stem}_Sanitized.docx"
        print(f"  {fpath.name}", end="  ", flush=True)
        try:
            sanitize_document(str(fpath), str(dest), ref_hashes)
            print(f"✓ → {dest.name}")
            ok += 1
        except Exception as exc:
            print(f"✗  {exc}")
            fail += 1

    print(f"\nDone. {ok} succeeded, {fail} failed.")
    print(f"Output: {out_dir}")


def main() -> None:
    if len(sys.argv) == 1:
        run_gui()
        return

    p = argparse.ArgumentParser(
        description="Sanitize DOCX files: remove PitchBook logos, replace brand "
                    "names, and remove people images near contact details."
    )
    p.add_argument("-i", "--input",  required=True,
                   help="Input .docx file or folder containing .docx files")
    p.add_argument("-o", "--output", required=True,
                   help="Output folder for sanitized documents")
    p.add_argument("-l", "--logo",
                   help="Reference PitchBook logo image for improved detection (optional)")
    p.add_argument("-v", "--verbose", action="store_true",
                   help="Enable verbose logging")
    args = p.parse_args()

    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)

    run_cli(args)


if __name__ == "__main__":
    main()
