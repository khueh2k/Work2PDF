"""Điểm khởi chạy (dùng cho PyInstaller hoặc chạy trực tiếp: python run.py)."""
import sys

from folder2pdf.cli import main

if __name__ == "__main__":
    sys.exit(main())
