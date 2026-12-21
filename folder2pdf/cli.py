"""Giao diện dòng lệnh."""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from . import __version__
from .core import Converter, Options, find_drawio, find_soffice, msoffice_available


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="folder2pdf",
        description="Xuất toàn bộ file Word, Excel, PowerPoint, draw.io... trong một thư mục sang PDF.")
    p.add_argument("input", nargs="?", help="Thư mục nguồn")
    p.add_argument("-o", "--output", help="Thư mục đích (mặc định: <nguồn>_pdf)")
    p.add_argument("--gui", action="store_true", help="Mở giao diện đồ hoạ")
    p.add_argument("--no-recursive", action="store_true", help="Không quét thư mục con")
    p.add_argument("--no-office", action="store_true", help="Bỏ qua Word/Excel/PowerPoint")
    p.add_argument("--no-drawio", action="store_true", help="Bỏ qua file draw.io")
    p.add_argument("--images", action="store_true", help="Chuyển cả ảnh (png, jpg...) sang PDF")
    p.add_argument("--copy-pdf", action="store_true", help="Sao chép cả các file PDF có sẵn")
    p.add_argument("--force", action="store_true", help="Chuyển lại kể cả khi PDF đã tồn tại")
    p.add_argument("-j", "--workers", type=int, default=max(1, min(4, (os.cpu_count() or 2) // 2)),
                   help="Số tiến trình song song (mặc định: %(default)s)")
    p.add_argument("--engine", choices=["auto", "libreoffice", "msoffice"], default="auto",
                   help="Engine cho file Office (msoffice chỉ trên Windows có cài Office)")
    p.add_argument("--soffice", help="Đường dẫn tới soffice (LibreOffice)")
    p.add_argument("--drawio", help="Đường dẫn tới draw.io Desktop")
    p.add_argument("--crop", action="store_true", help="Cắt sát nội dung khi xuất draw.io")
    p.add_argument("--merge", metavar="FILE.pdf", help="Gộp tất cả PDF thành một file (có bookmark)")
    p.add_argument("--timeout", type=int, default=300, help="Thời gian tối đa cho mỗi file (giây)")
    p.add_argument("--check", action="store_true", help="Kiểm tra các chương trình cần thiết rồi thoát")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    if args.check:
        print(f"LibreOffice : {find_soffice(args.soffice) or 'KHÔNG TÌM THẤY'}")
        print(f"draw.io     : {find_drawio(args.drawio) or 'KHÔNG TÌM THẤY'}")
        print(f"MS Office   : {'có' if msoffice_available() else 'không'}")
        try:
            import pypdf  # noqa: F401
            print("pypdf       : có")
        except ImportError:
            print("pypdf       : không (cần cho --merge)")
        try:
            import PIL  # noqa: F401
            print("Pillow      : có")
        except ImportError:
            print("Pillow      : không (cần cho --images)")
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
        print(f"Lỗi: {e}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("\nĐã dừng.", file=sys.stderr)
        return 130
    return 1 if any(not r.ok and not r.skipped for r in results) else 0
