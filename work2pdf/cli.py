"""Command-line interface."""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from . import __version__
from .core import Converter, Options, find_drawio, find_soffice, msoffice_available


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="work2pdf",
        description="Convert all Word, Excel, PowerPoint, draw.io... files in a folder to PDF.")
    p.add_argument("input", nargs="?", help="Source folder")
    p.add_argument("-o", "--output", help="Output folder (default: <source>_pdf)")
    p.add_argument("--gui", action="store_true", help="Open the graphical interface")
    p.add_argument("--no-recursive", action="store_true", help="Do not scan subfolders")
    p.add_argument("--no-office", action="store_true", help="Skip Word/Excel/PowerPoint")
    p.add_argument("--no-drawio", action="store_true", help="Skip draw.io files")
    p.add_argument("--images", action="store_true", help="Also convert images (png, jpg...) to PDF")
    p.add_argument("--copy-pdf", action="store_true", help="Also copy existing PDF files")
    p.add_argument("--force", action="store_true", help="Reconvert even if the PDF already exists")
    p.add_argument("-j", "--workers", type=int, default=max(1, min(4, (os.cpu_count() or 2) // 2)),
                   help="Number of parallel workers (default: %(default)s)")
    p.add_argument("--engine", choices=["auto", "libreoffice", "msoffice"], default="auto",
                   help="Engine for Office files (msoffice only on Windows with Office installed)")
    p.add_argument("--soffice", help="Path to soffice (LibreOffice)")
    p.add_argument("--drawio", help="Path to draw.io Desktop")
    p.add_argument("--crop", action="store_true", help="Crop to content when exporting draw.io")
    p.add_argument("--merge", metavar="FILE.pdf", help="Merge all PDFs into one file (with bookmarks)")
    p.add_argument("--timeout", type=int, default=300, help="Maximum time per file (seconds)")
    p.add_argument("--check", action="store_true", help="Check the required programs and exit")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    if args.check:
        print(f"LibreOffice : {find_soffice(args.soffice) or 'NOT FOUND'}")
        print(f"draw.io     : {find_drawio(args.drawio) or 'NOT FOUND'}")
        print(f"MS Office   : {'yes' if msoffice_available() else 'no'}")
        try:
            import pypdf  # noqa: F401
            print("pypdf       : yes")
        except ImportError:
            print("pypdf       : no (needed for --merge)")
        try:
            import PIL  # noqa: F401
            print("Pillow      : yes")
        except ImportError:
            print("Pillow      : no (needed for --images)")
        return 0

    if args.gui or not args.input:
        from .gui import run_gui
        return run_gui(args.input, args.output)

    inp = Path(args.input).expanduser()
    out = Path(args.output).expanduser() if args.output else inp.with_name(inp.name + "_pdf")
    opt = Options(
        input_dir=inp, output_dir=out,
        recursive=not args.no_recursive,
        include_office=not args.no_office,
        include_drawio=not args.no_drawio,
        include_images=args.images,
        copy_pdfs=args.copy_pdf,
        skip_existing=not args.force,
        workers=args.workers,
        engine=args.engine,
        soffice_path=args.soffice,
        drawio_path=args.drawio,
        drawio_crop=args.crop,
        merge_to=Path(args.merge).expanduser() if args.merge else None,
        timeout=args.timeout,
    )
    try:
        results = Converter(opt).run()
    except FileNotFoundError as e:
        print(f"Error: {e}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("\nStopped.", file=sys.stderr)
        return 130
    return 1 if any(not r.ok and not r.skipped for r in results) else 0
