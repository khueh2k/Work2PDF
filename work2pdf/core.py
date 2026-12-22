"""Conversion core: scan a folder and export each file to PDF.

Engine:
  - Word / Excel / PowerPoint / OpenDocument / RTF / TXT / CSV
        -> LibreOffice (default, works on every OS)
        -> Microsoft Office via COM (optional, Windows only, needs pywin32)
  - draw.io (.drawio, .dio, .drawio.xml) -> draw.io Desktop CLI
  - Images (png, jpg, bmp, gif, tiff, webp) -> Pillow
  - PDF -> copied as is
"""
from __future__ import annotations

import os
import platform
import shutil
import subprocess
import tempfile
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Iterable

WORD_EXT = {".doc", ".docx", ".docm", ".dot", ".dotx", ".odt", ".rtf", ".txt", ".wpd"}
EXCEL_EXT = {".xls", ".xlsx", ".xlsm", ".xlsb", ".ods", ".csv"}
PPT_EXT = {".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".odp"}
OFFICE_EXT = WORD_EXT | EXCEL_EXT | PPT_EXT | {".odg", ".vsd", ".vsdx"}
DRAWIO_EXT = {".drawio", ".dio"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
PDF_EXT = {".pdf"}

SYSTEM = platform.system()


# --------------------------------------------------------------------------
# Locate external programs
# --------------------------------------------------------------------------
def _first_existing(cands: Iterable[str | None]) -> str | None:
    for c in cands:
        if not c:
            continue
        found = shutil.which(c) if not os.path.isabs(c) else (c if os.path.isfile(c) else None)
        if found:
            return found
    return None


def find_soffice(custom: str | None = None) -> str | None:
    pf = os.environ.get("ProgramFiles", r"C:\Program Files")
    pf86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    return _first_existing([
        custom,
        "soffice", "libreoffice",
        os.path.join(pf, "LibreOffice", "program", "soffice.exe"),
        os.path.join(pf86, "LibreOffice", "program", "soffice.exe"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/libreoffice/program/soffice",
        "/snap/bin/libreoffice",
    ])


def find_drawio(custom: str | None = None) -> str | None:
    pf = os.environ.get("ProgramFiles", r"C:\Program Files")
    local = os.environ.get("LOCALAPPDATA", "")
    return _first_existing([
        custom,
        "drawio", "draw.io",
        os.path.join(pf, "draw.io", "draw.io.exe"),
        os.path.join(local, "Programs", "draw.io", "draw.io.exe") if local else None,
        "/Applications/draw.io.app/Contents/MacOS/draw.io",
        "/opt/drawio/drawio",
        "/snap/bin/drawio",
    ])


def msoffice_available() -> bool:
    if SYSTEM != "Windows":
        return False
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


# --------------------------------------------------------------------------
# Data types
# --------------------------------------------------------------------------
@dataclass
class Job:
    src: Path
    dst: Path
    kind: str  # office | drawio | image | pdf


@dataclass
class Result:
    job: Job
    ok: bool
    skipped: bool = False
    message: str = ""
    seconds: float = 0.0


@dataclass
class Options:
    input_dir: Path
    output_dir: Path
    recursive: bool = True
    include_office: bool = True
    include_drawio: bool = True
    include_images: bool = False
    copy_pdfs: bool = False
    skip_existing: bool = True          # skip if the PDF is newer than the source
    workers: int = 2
    engine: str = "auto"                # auto | libreoffice | msoffice
    soffice_path: str | None = None
    drawio_path: str | None = None
    drawio_crop: bool = False
    merge_to: Path | None = None        # merge everything into one PDF
    timeout: int = 300
    exclude_dirs: set[str] = field(default_factory=lambda: {".git", "__pycache__", "node_modules"})


def is_drawio(p: Path) -> bool:
    n = p.name.lower()
    return p.suffix.lower() in DRAWIO_EXT or n.endswith(".drawio.xml") or n.endswith(".drawio.svg") \
        or n.endswith(".drawio.png")


def classify(p: Path, opt: Options) -> str | None:
    name = p.name
    if name.startswith("~$") or name.startswith(".~lock"):   # Office temporary lock files
        return None
    if is_drawio(p):
        return "drawio" if opt.include_drawio else None
    ext = p.suffix.lower()
    if ext in OFFICE_EXT:
        return "office" if opt.include_office else None
    if ext in IMAGE_EXT:
        return "image" if opt.include_images else None
    if ext in PDF_EXT:
        return "pdf" if opt.copy_pdfs else None
    return None


def scan(opt: Options) -> list[Job]:
    """Scan the folder and return the jobs to run (keeping the folder structure)."""
    inp, out = opt.input_dir.resolve(), opt.output_dir.resolve()
    files: list[tuple[Path, str]] = []
    if opt.recursive:
        for root, dirs, names in os.walk(inp):
            rootp = Path(root)
            dirs[:] = sorted(d for d in dirs
                             if d not in opt.exclude_dirs and (rootp / d).resolve() != out)
            for n in sorted(names):
                p = rootp / n
                k = classify(p, opt)
                if k:
                    files.append((p, k))
    else:
        for p in sorted(inp.iterdir()):
            if p.is_file():
                k = classify(p, opt)
                if k:
                    files.append((p, k))

    # Output name: <name>.pdf; on a clash (e.g. report.docx & report.xlsx) append the source extension.
    def stem_of(p: Path) -> str:
        n = p.name
        for multi in (".drawio.xml", ".drawio.svg", ".drawio.png"):
            if n.lower().endswith(multi):
                return n[: -len(multi)]
        return p.stem

    seen: dict[Path, int] = {}
    for p, _ in files:
        key = (out / p.parent.relative_to(inp) / (stem_of(p) + ".pdf")).as_posix().lower()
        seen[key] = seen.get(key, 0) + 1

    jobs = []
    for p, k in files:
        rel_dir = p.parent.relative_to(inp)
        stem = stem_of(p)
        key = (out / rel_dir / (stem + ".pdf")).as_posix().lower()
        if seen[key] > 1:
            ext = p.name[len(stem):].lstrip(".").replace(".", "_")
            stem = f"{stem}_{ext}"
        jobs.append(Job(p, out / rel_dir / (stem + ".pdf"), k))
    return jobs


# --------------------------------------------------------------------------
# Conversion engines
# --------------------------------------------------------------------------
def _run(cmd: list[str], timeout: int, env: dict | None = None) -> subprocess.CompletedProcess:
    kw = {}
    if SYSTEM == "Windows":
        kw["creationflags"] = 0x08000000  # CREATE_NO_WINDOW
    return subprocess.run(cmd, capture_output=True, text=True, timeout=timeout,
                          env=env, errors="replace", **kw)


class LibreOfficeEngine:
    """Each thread uses its own profile so conversions can run in parallel."""

    def __init__(self, soffice: str, timeout: int):
        self.soffice = soffice
        self.timeout = timeout
        self._local = threading.local()
        self._profiles: list[str] = []
        self._lock = threading.Lock()

    def _profile(self) -> str:
        if not hasattr(self._local, "profile"):
            d = tempfile.mkdtemp(prefix="work2pdf_lo_")
            self._local.profile = d
            with self._lock:
                self._profiles.append(d)
        return self._local.profile

    def convert(self, src: Path, dst: Path) -> None:
        profile_url = Path(self._profile()).as_uri()
        with tempfile.TemporaryDirectory(prefix="work2pdf_out_") as tmp:
            ext = src.suffix.lower()
            filt = "pdf"
            if ext in EXCEL_EXT:
                # Export every sheet, each using its own print area / page setup.
                filt = 'pdf:calc_pdf_Export'
            elif ext in PPT_EXT:
                filt = 'pdf:impress_pdf_Export'
            elif ext in WORD_EXT:
                filt = 'pdf:writer_pdf_Export'
            cmd = [self.soffice, f"-env:UserInstallation={profile_url}", "--headless",
                   "--norestore", "--nolockcheck", "--nodefault", "--nofirststartwizard",
                   "--convert-to", filt, "--outdir", tmp, str(src)]
            r = _run(cmd, self.timeout)
            produced = list(Path(tmp).glob("*.pdf"))
            if not produced:
                raise RuntimeError(f"LibreOffice did not produce a PDF. {r.stderr.strip() or r.stdout.strip()}")
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(produced[0]), dst)

    def close(self):
        for d in self._profiles:
            shutil.rmtree(d, ignore_errors=True)


class MSOfficeEngine:
    """Use the real Word/Excel/PowerPoint on Windows (most faithful output)."""

    def __init__(self):
        import pythoncom  # noqa: F401  (check that pywin32 is installed)

    def convert(self, src: Path, dst: Path) -> None:
        import pythoncom
        import win32com.client as wc
        pythoncom.CoInitialize()
        dst.parent.mkdir(parents=True, exist_ok=True)
        s, d = str(src.resolve()), str(dst.resolve())
        ext = src.suffix.lower()
        try:
            if ext in WORD_EXT:
                app = wc.DispatchEx("Word.Application"); app.Visible = False; app.DisplayAlerts = 0
                try:
                    doc = app.Documents.Open(s, ReadOnly=True, AddToRecentFiles=False, ConfirmConversions=False)
                    doc.ExportAsFixedFormat(d, 17)  # wdExportFormatPDF
                    doc.Close(0)
                finally:
                    app.Quit()
            elif ext in EXCEL_EXT:
                app = wc.DispatchEx("Excel.Application"); app.Visible = False; app.DisplayAlerts = False
                try:
                    wb = app.Workbooks.Open(s, ReadOnly=True, UpdateLinks=0)
                    wb.ExportAsFixedFormat(0, d)  # xlTypePDF, whole workbook
                    wb.Close(False)
                finally:
                    app.Quit()
            elif ext in PPT_EXT:
                app = wc.DispatchEx("PowerPoint.Application")
                try:
                    pres = app.Presentations.Open(s, ReadOnly=True, WithWindow=False)
                    pres.SaveAs(d, 32)  # ppSaveAsPDF
                    pres.Close()
                finally:
                    app.Quit()
            else:
                raise RuntimeError("MS Office does not support this format")
        finally:
            pythoncom.CoUninitialize()


class DrawioEngine:
    def __init__(self, drawio: str, timeout: int, crop: bool):
        self.drawio = drawio
        self.timeout = timeout
        self.crop = crop
        self.use_xvfb = (SYSTEM == "Linux" and not os.environ.get("DISPLAY")
                         and not os.environ.get("WAYLAND_DISPLAY") and shutil.which("xvfb-run"))

    def convert(self, src: Path, dst: Path) -> None:
        dst.parent.mkdir(parents=True, exist_ok=True)
        cmd = [self.drawio, "--export", "--format", "pdf", "--all-pages",
               "--output", str(dst)]
        if self.crop:
            cmd.append("--crop")
        if SYSTEM == "Linux":
            cmd.append("--no-sandbox")
        cmd.append(str(src))
        if self.use_xvfb:
            cmd = ["xvfb-run", "-a"] + cmd
        r = _run(cmd, self.timeout)
        if not dst.exists() or dst.stat().st_size == 0:
            raise RuntimeError(f"draw.io did not produce a PDF. {(r.stderr or r.stdout).strip()[-500:]}")


def convert_image(src: Path, dst: Path) -> None:
    from PIL import Image
    dst.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(src) as im:
        frames = []
        try:
            n = getattr(im, "n_frames", 1)
        except Exception:
            n = 1
        for i in range(n if src.suffix.lower() in {".tif", ".tiff"} else 1):
            im.seek(i)
            frames.append(im.convert("RGB"))
        frames[0].save(dst, "PDF", resolution=150, save_all=True, append_images=frames[1:])


# --------------------------------------------------------------------------
# Orchestration
# --------------------------------------------------------------------------
class Converter:
    def __init__(self, opt: Options,
                 log: Callable[[str], None] = print,
                 progress: Callable[[int, int, Result], None] | None = None):
        self.opt = opt
        self.log = log
        self.progress = progress
        self._cancel = threading.Event()

    def cancel(self):
        self._cancel.set()

    def check_tools(self, jobs: list[Job]) -> dict[str, str]:
        """Return {kind: error} for file types whose program is missing."""
        missing = {}
        kinds = {j.kind for j in jobs}
        if "office" in kinds:
            eng = self.opt.engine
            if eng == "msoffice" and not msoffice_available():
                missing["office"] = "MS Office is not available (needs Windows + Office + 'pip install pywin32')."
            elif eng != "msoffice" and not (find_soffice(self.opt.soffice_path)
                                             or (eng == "auto" and msoffice_available())):
                missing["office"] = ("LibreOffice not found. Install it from https://www.libreoffice.org/download "
                                     "or set the soffice path.")
        if "drawio" in kinds and not find_drawio(self.opt.drawio_path):
            missing["drawio"] = ("draw.io Desktop not found. Install it from "
                                 "https://github.com/jgraph/drawio-desktop/releases or set its path.")
        if "image" in kinds:
            try:
                import PIL  # noqa: F401
            except ImportError:
                missing["image"] = "Pillow is missing: pip install pillow"
        return missing

    def run(self) -> list[Result]:
        opt = self.opt
        if not opt.input_dir.is_dir():
            raise FileNotFoundError(f"Source folder does not exist: {opt.input_dir}")
        opt.output_dir.mkdir(parents=True, exist_ok=True)

        jobs = scan(opt)
        self.log(f"Found {len(jobs)} file(s) to process.")
        if not jobs:
            return []

        missing = self.check_tools(jobs)
        for k, msg in missing.items():
            self.log(f"[WARNING] {msg}")

        # Choose the Office engine
        office = None
        office_workers = opt.workers
        if "office" not in missing and any(j.kind == "office" for j in jobs):
            want_ms = opt.engine == "msoffice" or (opt.engine == "auto" and not find_soffice(opt.soffice_path)
                                                   and msoffice_available())
            if want_ms:
                office = MSOfficeEngine()
                office_workers = 1          # Office COM is unstable when run in parallel
                self.log("Office engine: Microsoft Office")
            else:
                office = LibreOfficeEngine(find_soffice(opt.soffice_path), opt.timeout)
                self.log(f"Office engine: LibreOffice ({office.soffice})")
        drawio = None
        if "drawio" not in missing and any(j.kind == "drawio" for j in jobs):
            drawio = DrawioEngine(find_drawio(opt.drawio_path), opt.timeout, opt.drawio_crop)
            self.log(f"draw.io engine: {drawio.drawio}")

        def work(job: Job) -> Result:
            t0 = time.time()
            if self._cancel.is_set():
                return Result(job, False, skipped=True, message="Cancelled")
            if job.kind in missing:
                return Result(job, False, message=missing[job.kind])
            if opt.skip_existing and job.dst.exists() and job.dst.stat().st_mtime >= job.src.stat().st_mtime:
                return Result(job, True, skipped=True, message="A newer PDF already exists, skipped")
            try:
                if job.kind == "office":
                    office.convert(job.src, job.dst)
                elif job.kind == "drawio":
                    drawio.convert(job.src, job.dst)
                elif job.kind == "image":
                    convert_image(job.src, job.dst)
                elif job.kind == "pdf":
                    job.dst.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(job.src, job.dst)
                return Result(job, True, seconds=time.time() - t0)
            except subprocess.TimeoutExpired:
                return Result(job, False, message=f"Timed out ({opt.timeout}s)", seconds=time.time() - t0)
            except Exception as e:  # noqa: BLE001
                return Result(job, False, message=str(e), seconds=time.time() - t0)

        results: list[Result] = []
        # MS Office runs sequentially; everything else in parallel.
        seq = [j for j in jobs if j.kind == "office" and isinstance(office, MSOfficeEngine)]
        par = [j for j in jobs if j not in seq]
        done = 0
        total = len(jobs)

        def report(r: Result):
            nonlocal done
            done += 1
            results.append(r)
            rel = r.job.src.relative_to(opt.input_dir.resolve()) if r.job.src.is_relative_to(
                opt.input_dir.resolve()) else r.job.src
            tag = "SKIPPED" if r.skipped else ("OK" if r.ok else "ERROR")
            extra = f" - {r.message}" if r.message and not r.ok or r.skipped else ""
            self.log(f"[{done}/{total}] {tag}: {rel}{extra}" + (f" ({r.seconds:.1f}s)" if r.ok and not r.skipped else ""))
            if self.progress:
                self.progress(done, total, r)

        try:
            for j in seq:
                report(work(j))
            with ThreadPoolExecutor(max_workers=max(1, office_workers)) as ex:
                futs = [ex.submit(work, j) for j in par]
                for f in as_completed(futs):
                    report(f.result())
        finally:
            if isinstance(office, LibreOfficeEngine):
                office.close()

        # Sort results in scan order so the merge keeps that order
        order = {id(j): i for i, j in enumerate(jobs)}
        results.sort(key=lambda r: order[id(r.job)])

        if opt.merge_to and not self._cancel.is_set():
            self.merge([r.job.dst for r in results if r.ok and r.job.dst.exists()], opt.merge_to)

        ok = sum(1 for r in results if r.ok and not r.skipped)
        sk = sum(1 for r in results if r.skipped)
        err = sum(1 for r in results if not r.ok and not r.skipped)
        self.log(f"Done: {ok} converted, {sk} skipped, {err} failed. PDF folder: {opt.output_dir}")
        if err:
            self.log("Failures:")
            for r in results:
                if not r.ok and not r.skipped:
                    self.log(f"  - {r.job.src}: {r.message}")
        return results

    def merge(self, pdfs: list[Path], target: Path) -> None:
        try:
            from pypdf import PdfReader, PdfWriter
        except ImportError:
            self.log("[WARNING] pypdf is missing, cannot merge: pip install pypdf")
            return
        target.parent.mkdir(parents=True, exist_ok=True)
        w = PdfWriter()
        base = self.opt.output_dir.resolve()
        for p in pdfs:
            if p.resolve() == target.resolve():
                continue
            try:
                start = len(w.pages)
                r = PdfReader(str(p))
                for page in r.pages:
                    w.add_page(page)
                label = str(p.resolve().relative_to(base)) if p.resolve().is_relative_to(base) else p.name
                w.add_outline_item(label, start)   # one bookmark per file
            except Exception as e:  # noqa: BLE001
                self.log(f"[WARNING] Could not merge {p}: {e}")
        with open(target, "wb") as f:
            w.write(f)
        self.log(f"Merged {len(pdfs)} PDF(s) into: {target}")
