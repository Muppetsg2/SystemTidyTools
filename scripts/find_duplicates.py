#!/usr/bin/env python3
"""
find_duplicates.py - fast duplicate file finder with an HTML report (Python 3.8+)

Files are compared in 4 stages; every stage only looks at the candidates
that survived the previous one:
  1. File size                - no file content is read
  2. Quick checksum           - BLAKE2b of the first and last 64 KiB
  3. Full checksum            - BLAKE2b of the whole content
  4. Byte-by-byte comparison  - final confirmation (can be disabled)

Modes:
  tree    - a duplicate may live anywhere inside the chosen folder
            (e.g. a file in subfolder A and the same file in B or in A/AA)
  folder  - every folder is checked on its own: only files lying directly
            in the same folder are compared (A with A, AA with AA)

Usage:
  python find_duplicates.py                          (interactive mode)
  python find_duplicates.py "D:\\Photos"
  python find_duplicates.py "D:\\Photos" --mode folder
  python find_duplicates.py "D:\\Photos" --report report.html --threads 8 --lang en
  python find_duplicates.py --help                   (all options)

The report offers a deletion script matching the operating system the tool
ran on: PowerShell (.ps1) on Windows, bash (.sh) on Linux and macOS.
No third-party packages are required.
"""

import argparse
import datetime as dt
import fnmatch
import hashlib
import html
import json
import locale
import mimetypes
import os
import secrets
import stat
import sys
import threading
import time
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

VERSION = "1.1"
IS_WINDOWS = os.name == "nt"
CHUNK = 64 * 1024  # stage 2: bytes taken from the start and from the end
BUFFER = 1024 * 1024  # stages 3 and 4: read block size
BYTE_BATCH = 32  # stage 4: files compared against the reference at once

# Windows attributes of "cloud-only" files (OneDrive etc.) - reading them forces a download
_ATTR_CLOUD = 0x00400000 | 0x00040000 | 0x00001000  # RECALL_ON_DATA_ACCESS | RECALL_ON_OPEN | OFFLINE
_ATTR_HIDDEN = 0x2 | 0x4  # HIDDEN | SYSTEM
_TAG_JUNCTION = getattr(stat, "IO_REPARSE_TAG_MOUNT_POINT", 0xA0000003)
_TAG_SYMLINK = getattr(stat, "IO_REPARSE_TAG_SYMLINK", 0xA000000C)

CATEGORIES = {
    "image": "jpg jpeg jpe jfif png gif bmp tif tiff webp heic heif avif ico svg psd raw cr2 cr3 nef arw dng orf rw2",
    "video": "mp4 m4v mkv avi mov wmv flv webm mpg mpeg 3gp ts mts m2ts vob",
    "audio": "mp3 wav flac aac ogg oga wma m4a opus aiff aif mid midi",
    "document": "pdf doc docx odt rtf txt md xls xlsx xlsm ods csv ppt pptx odp epub mobi djvu pages numbers key",
    "archive": "zip rar 7z tar gz tgz bz2 xz iso img dmg cab",
    "program": "exe msi dll sys bat cmd ps1 vbs jar apk app deb rpm appimage",
    "code": "py js ts jsx tsx html htm css scss json xml c cpp h hpp cs java go rs php rb sql yml yaml ini cfg toml sh",
}
EXT_CATEGORY = {e: k for k, lst in CATEGORIES.items() for e in lst.split()}


# --------------------------------------------------------------------------- translations

MESSAGES = {
    "en": {
        "app_title": "Duplicate file finder",
        "lang_prompt": "Language / Język: en = English, pl = Polski [{0}]: ",
        "pick_folder": "Select a folder in the dialog window...",
        "dialog_title": "Select a folder to scan",
        "enter_path": "Enter folder path: ",
        "mode_header": "Search mode:",
        "mode_opt1": "  1 - tree:   duplicates anywhere in the folder, also across subfolders",
        "mode_opt2": "  2 - folder: each folder separately, only files lying side by side",
        "mode_choose": "Choose 1 or 2 [1]: ",
        "press_enter": "\nPress Enter to exit...",
        "interrupted": "\nInterrupted.",
        "err_no_folder": "Error: folder does not exist: {0!r}",
        "lbl_folder": "Folder:  ",
        "lbl_mode": "Mode:    ",
        "lbl_threads": "Threads: ",
        "mode_tree": "tree (whole folder tree)",
        "mode_folder": "folder (each folder checked separately)",
        "scanning": "Scanning",
        "found": "Found {files} ({size})",
        "cloud_skipped": ", skipped {files} available only in the cloud",
        "stage1": "Stage 1/4 size: {cands} (groups: {groups})",
        "stage2": "Stage 2/4 quick checksum",
        "stage3": "Stage 3/4 full checksum",
        "stage4": "Stage 4/4 byte-by-byte",
        "sum_groups": "Duplicate groups:   ",
        "sum_redundant": "Redundant copies:   ",
        "sum_reclaim": "Space to reclaim:   ",
        "sum_time": "Time:               ",
        "sum_errors": "Read errors:        ",
        "sum_errors_note": "(details in the report)",
        "sum_report": "Report:             ",
        "changed": "file changed during the scan",
        "report_name": "duplicates_report",
        "h_description": "Fast duplicate file finder with an HTML report.",
        "h_folder": "folder to scan (omit it for interactive mode)",
        "h_mode": "tree = anywhere in the folder tree (default); folder = each folder separately",
        "h_report": "path of the HTML report (default: duplicates_report_DATE.html)",
        "h_threads": "number of reader threads (HDD: 1-2, SSD/NVMe: 4-16)",
        "h_min_size": "skip files smaller than this many bytes (default 1 = skip empty files)",
        "h_no_byte": "skip stage 4 (byte-by-byte) - faster, the result is still practically certain",
        "h_skip_hidden": "skip hidden and system files and folders",
        "h_cloud": "include OneDrive cloud-only files (forces their download)",
        "h_exclude": "skip files/folders matching a pattern, e.g. --exclude .git --exclude *.tmp",
        "h_no_open": "do not open the report in the browser",
        "h_lang": "language of messages and of the report: en or pl (default: system language)",
    },
    "pl": {
        "app_title": "Wyszukiwanie duplikatów plików",
        "lang_prompt": "Language / Język: en = English, pl = Polski [{0}]: ",
        "pick_folder": "Wybierz folder w oknie dialogowym...",
        "dialog_title": "Wybierz folder do przeszukania",
        "enter_path": "Podaj ścieżkę folderu: ",
        "mode_header": "Tryb wyszukiwania:",
        "mode_opt1": "  1 - tree:   duplikaty w całym folderze, także między podfolderami",
        "mode_opt2": "  2 - folder: każdy folder osobno, tylko pliki leżące obok siebie",
        "mode_choose": "Wybierz 1 lub 2 [1]: ",
        "press_enter": "\nNaciśnij Enter, aby zakończyć...",
        "interrupted": "\nPrzerwano.",
        "err_no_folder": "Błąd: folder nie istnieje: {0!r}",
        "lbl_folder": "Folder:  ",
        "lbl_mode": "Tryb:    ",
        "lbl_threads": "Wątki:   ",
        "mode_tree": "tree (całe drzewo folderów)",
        "mode_folder": "folder (każdy folder sprawdzany osobno)",
        "scanning": "Skanowanie",
        "found": "Znaleziono {files} ({size})",
        "cloud_skipped": ", pominięto {files} dostępnych tylko w chmurze",
        "stage1": "Etap 1/4 rozmiar: {cands} (grup: {groups})",
        "stage2": "Etap 2/4 szybka suma",
        "stage3": "Etap 3/4 pełna suma",
        "stage4": "Etap 4/4 bajt po bajcie",
        "sum_groups": "Grupy duplikatów:   ",
        "sum_redundant": "Zbędne kopie:       ",
        "sum_reclaim": "Do odzyskania:      ",
        "sum_time": "Czas:               ",
        "sum_errors": "Błędy odczytu:      ",
        "sum_errors_note": "(szczegóły w raporcie)",
        "sum_report": "Raport:             ",
        "changed": "plik zmienił się w trakcie skanowania",
        "report_name": "raport_duplikatow",
        "h_description": "Szybkie wyszukiwanie zduplikowanych plików z raportem HTML.",
        "h_folder": "folder do przeszukania (bez podania: tryb interaktywny)",
        "h_mode": "tree = w całym drzewie folderów (domyślnie); folder = każdy folder osobno",
        "h_report": "ścieżka raportu HTML (domyślnie: raport_duplikatow_DATA.html)",
        "h_threads": "liczba wątków odczytu (HDD: 1-2, SSD/NVMe: 4-16)",
        "h_min_size": "pomijaj pliki mniejsze niż tyle bajtów (domyślnie 1 = pomija puste)",
        "h_no_byte": "pomiń etap 4 (bajt po bajcie) - szybciej, wynik i tak praktycznie pewny",
        "h_skip_hidden": "pomijaj ukryte i systemowe pliki oraz foldery",
        "h_cloud": "uwzględnij pliki OneDrive dostępne tylko w chmurze (wymusi ich pobranie)",
        "h_exclude": "pomijaj pliki/foldery pasujące do wzorca, np. --exclude .git --exclude *.tmp",
        "h_no_open": "nie otwieraj raportu w przeglądarce",
        "h_lang": "język komunikatów i raportu: en lub pl (domyślnie: język systemu)",
    },
}

# Plural forms: English (one, other); Polish (one, few, many)
PLURALS = {
    "en": {"file": ("file", "files"), "candidate": ("candidate", "candidates")},
    "pl": {"file": ("plik", "pliki", "plików"), "candidate": ("kandydat", "kandydatów", "kandydatów")},
}

LANG = "en"


def tr(key, *args, **kwargs):
    """Return the translated message for the current language."""
    msg = MESSAGES[LANG].get(key) or MESSAGES["en"][key]
    return msg.format(*args, **kwargs) if (args or kwargs) else msg


def plural(n, key):
    """Number followed by the correctly inflected noun, e.g. '5 files' / '5 plików'."""
    forms = PLURALS[LANG][key]
    if LANG == "pl":
        if n == 1:
            form = forms[0]
        elif 2 <= n % 10 <= 4 and not 12 <= n % 100 <= 14:
            form = forms[1]
        else:
            form = forms[2]
    else:
        form = forms[0] if n == 1 else forms[1]
    return f"{fmt_int(n)} {form}"


def detect_language():
    """Guess the user's language from the OS settings (Polish or English)."""
    try:
        if IS_WINDOWS:
            import ctypes

            lang_id = ctypes.windll.kernel32.GetUserDefaultUILanguage()
            return "pl" if (lang_id & 0x3FF) == 0x15 else "en"  # 0x15 = LANG_POLISH
    except Exception:
        pass
    for var in ("LC_ALL", "LC_MESSAGES", "LANG", "LANGUAGE"):
        value = os.environ.get(var, "")
        if value and value not in ("C", "POSIX", "C.UTF-8"):
            return "pl" if value.lower().startswith("pl") else "en"
    try:
        loc = (locale.getlocale()[0] or "").lower()
        return "pl" if loc.startswith(("pl", "polish")) else "en"
    except Exception:
        return "en"


def detect_platform():
    if IS_WINDOWS:
        return "windows"
    if sys.platform == "darwin":
        return "macos"
    return "linux"


# --------------------------------------------------------------------------- helpers


def long_path(p: str) -> str:
    """Add the \\\\?\\ prefix to long paths on Windows (over 260 characters)."""
    if IS_WINDOWS and len(p) >= 240 and not p.startswith("\\\\?\\"):
        if p.startswith("\\\\"):
            return "\\\\?\\UNC\\" + p[2:]
        return "\\\\?\\" + p
    return p


def fmt_int(n: int) -> str:
    s = f"{n:,}"
    return s.replace(",", " ") if LANG == "pl" else s


def fmt_size(b: float) -> str:
    units = ["B", "KB", "MB", "GB", "TB"]
    i = 0
    while b >= 1024 and i < len(units) - 1:
        b /= 1024
        i += 1
    if i == 0:
        return f"{int(b)} B"
    value = f"{b:.2f}"
    return (value.replace(".", ",") if LANG == "pl" else value) + " " + units[i]


def fmt_duration(s: float) -> str:
    if s < 60:
        value = f"{s:.1f}"
        return (value.replace(".", ",") if LANG == "pl" else value) + " s"
    m, s = divmod(int(s), 60)
    if m < 60:
        return f"{m} min {s} s"
    h, m = divmod(m, 60)
    return f"{h} h {m} min"


def to_url(p: str, is_dir: bool = False) -> str:
    try:
        u = Path(p).as_uri()
        return u + "/" if is_dir and not u.endswith("/") else u
    except ValueError:
        return ""


class FileEntry:
    __slots__ = ("path", "dir", "size", "mtime", "quick")

    def __init__(self, path, directory, size, mtime):
        self.path = path
        self.dir = directory
        self.size = size
        self.mtime = mtime
        self.quick = None  # result of stage 2


class Errors:
    """Thread-safe list of (path, message) read errors."""

    def __init__(self):
        self.items = []
        self.lock = threading.Lock()

    def add(self, path, exc):
        with self.lock:
            self.items.append((str(path), str(getattr(exc, "strerror", None) or exc)))


class Progress:
    """Single-line console progress bar (thread-safe)."""

    def __init__(self, label, total_files=0, total_bytes=0):
        self.label, self.total_files, self.total_bytes = label, total_files, total_bytes
        self.files = self.bytes = 0
        self.start = time.monotonic()
        self.last = 0.0
        self.lock = threading.Lock()

    def step(self, files=0, nbytes=0):
        with self.lock:
            self.files += files
            self.bytes += nbytes
            now = time.monotonic()
            if now - self.last >= 0.25:
                self.last = now
                self._show(now)

    def _show(self, now):
        elapsed = max(now - self.start, 1e-6)
        if self.total_files:
            text = f"{fmt_int(self.files)}/{plural(self.total_files, 'file')}"
        else:
            text = plural(self.files, "file")
        line = f"\r  {self.label}: {text}"
        if self.total_bytes:
            pct = 100 * self.bytes / self.total_bytes
            line += (
                f"  {fmt_size(self.bytes)}/{fmt_size(self.total_bytes)} ({pct:.0f}%)"
                f"  {fmt_size(self.bytes / elapsed)}/s"
            )
        sys.stdout.write(line.ljust(100)[:118])
        sys.stdout.flush()

    def finish(self):
        self._show(time.monotonic())
        sys.stdout.write("\n")
        sys.stdout.flush()


# --------------------------------------------------------------------------- scanning


def matches_any(name, patterns):
    name = name.lower()
    return any(fnmatch.fnmatch(name, p.lower()) for p in patterns)


def scan(root, opts, errors):
    """Collect all regular files under root (symlinks and junctions are skipped)."""
    files = []
    cloud_skipped = 0
    progress = Progress(tr("scanning"))
    stack = [root]
    while stack:
        directory = stack.pop()
        try:
            it = os.scandir(long_path(directory))
        except OSError as e:
            errors.add(directory, e)
            continue
        with it:
            for entry in it:
                try:
                    name = entry.name
                    if entry.is_dir(follow_symlinks=False):
                        st = entry.stat(follow_symlinks=False)
                        if getattr(st, "st_reparse_tag", 0) in (_TAG_JUNCTION, _TAG_SYMLINK):
                            continue
                        if opts.skip_hidden and (
                            getattr(st, "st_file_attributes", 0) & _ATTR_HIDDEN
                            or (not IS_WINDOWS and name.startswith("."))
                        ):
                            continue
                        if opts.exclude and matches_any(name, opts.exclude):
                            continue
                        stack.append(os.path.join(directory, name))
                    elif entry.is_file(follow_symlinks=False):
                        st = entry.stat(follow_symlinks=False)
                        attrs = getattr(st, "st_file_attributes", 0)
                        if opts.skip_hidden and (attrs & _ATTR_HIDDEN or (not IS_WINDOWS and name.startswith("."))):
                            continue
                        if not opts.cloud and attrs & _ATTR_CLOUD:
                            cloud_skipped += 1
                            continue
                        if st.st_size < opts.min_size:
                            continue
                        if opts.exclude and matches_any(name, opts.exclude):
                            continue
                        files.append(FileEntry(os.path.join(directory, name), directory, st.st_size, st.st_mtime))
                        progress.step(files=1)
                except OSError as e:
                    errors.add(os.path.join(directory, entry.name), e)
    progress.finish()
    return files, cloud_skipped


# --------------------------------------------------------------------------- comparison stages

_local = threading.local()


def _thread_buffer():
    buf = getattr(_local, "buf", None)
    if buf is None:
        buf = _local.buf = bytearray(BUFFER)
    return buf


def quick_hash(f: FileEntry, progress: Progress):
    """Stage 2: BLAKE2b of the first and last CHUNK bytes. Small files are hashed whole."""
    with open(long_path(f.path), "rb") as fh:
        if f.size <= 2 * CHUNK:
            data = fh.read()
            if len(data) != f.size:
                raise OSError(tr("changed"))
            progress.step(1, len(data))
            return hashlib.blake2b(data, digest_size=20).digest()
        head = fh.read(CHUNK)
        fh.seek(-CHUNK, os.SEEK_END)
        tail = fh.read(CHUNK)
    h = hashlib.blake2b(head, digest_size=20)
    h.update(tail)
    progress.step(1, 2 * CHUNK)
    return h.digest()


def full_hash(f: FileEntry, progress: Progress):
    """Stage 3: BLAKE2b of the whole file content."""
    if f.size <= 2 * CHUNK:  # the whole file was already hashed in stage 2
        progress.step(1, f.size)
        return f.quick
    h = hashlib.blake2b(digest_size=32)
    buf = _thread_buffer()
    view = memoryview(buf)
    total = 0
    with open(long_path(f.path), "rb", buffering=0) as fh:
        while True:
            n = fh.readinto(buf)
            if not n:
                break
            h.update(view[:n])
            total += n
            progress.step(0, n)
    if total != f.size:
        raise OSError(tr("changed"))
    progress.step(1, 0)
    return h.digest()


def _compare_batch(reference: FileEntry, batch, progress, errors):
    """Read the reference and a batch of files block by block in lockstep.
    Returns (equal, different)."""
    handles = []
    for f in batch:
        try:
            handles.append([f, open(long_path(f.path), "rb", buffering=0)])
        except OSError as e:
            errors.add(f.path, e)
            progress.step(1, 0)
    different = []
    try:
        with open(long_path(reference.path), "rb", buffering=0) as ref:
            while handles:
                block = ref.read(BUFFER)
                progress.step(0, len(block))
                still_equal = []
                for item in handles:
                    f, fh = item
                    try:
                        other = fh.read(BUFFER) if block else fh.read(1)
                    except OSError as e:
                        errors.add(f.path, e)
                        fh.close()
                        progress.step(1, 0)
                        continue
                    progress.step(0, len(other))
                    if other != block:
                        different.append(f)
                        fh.close()
                        progress.step(1, 0)
                    else:
                        still_equal.append(item)
                handles = still_equal
                if not block:
                    break
    finally:
        for _, fh in handles:
            fh.close()
    equal = [f for f, _ in handles]
    progress.step(len(equal), 0)
    return equal, different


def byte_compare_group(group, progress, errors):
    """Stage 4: split a group into classes of byte-identical files (only classes > 1)."""
    result = []
    rest = list(group)
    while len(rest) > 1:
        reference, candidates = rest[0], rest[1:]
        try:
            with open(long_path(reference.path), "rb"):
                pass
        except OSError as e:
            errors.add(reference.path, e)
            progress.step(1, 0)
            rest = candidates
            continue
        equal, different = [reference], []
        progress.step(1, 0)
        for i in range(0, len(candidates), BYTE_BATCH):
            eq, diff = _compare_batch(reference, candidates[i : i + BYTE_BATCH], progress, errors)
            equal += eq
            different += diff
        if len(equal) > 1:
            result.append(equal)
        rest = different
    return result


def hash_stage(groups, func, label, threads, errors, store_as=None):
    """Compute a key for every file and split each group by that key."""
    tasks = sorted((f for g in groups for f in g), key=lambda f: -f.size)
    total_bytes = sum(min(f.size, 2 * CHUNK) if func is quick_hash else f.size for f in tasks)
    progress = Progress(label, len(tasks), total_bytes)

    def safe(f):
        try:
            return func(f, progress)
        except OSError as e:
            errors.add(f.path, e)
            progress.step(1, 0)
            return None

    with ThreadPoolExecutor(max_workers=threads) as ex:
        results = dict(zip(map(id, tasks), ex.map(safe, tasks)))
    progress.finish()

    new_groups = []
    for g in groups:
        buckets = {}
        for f in g:
            key = results.get(id(f))
            if key is None:
                continue
            if store_as:
                setattr(f, store_as, key)
            buckets.setdefault(key, []).append(f)
        new_groups.extend(b for b in buckets.values() if len(b) > 1)
    return new_groups


def byte_stage(groups, threads, errors):
    total_files = sum(len(g) for g in groups)
    progress = Progress(tr("stage4"), total_files, sum(f.size for g in groups for f in g))
    ordered = sorted(groups, key=lambda g: -g[0].size * len(g))
    with ThreadPoolExecutor(max_workers=threads) as ex:
        results = list(ex.map(lambda g: byte_compare_group(g, progress, errors), ordered))
    progress.finish()
    return [cls for r in results for cls in r]


# --------------------------------------------------------------------------- report


def file_info(f: FileEntry):
    name = os.path.basename(f.path)
    ext = os.path.splitext(name)[1].lower()
    mime = mimetypes.guess_type(name)[0] or ""
    cat = EXT_CATEGORY.get(ext[1:], "")
    if not cat and mime:
        cat = {"image": "image", "video": "video", "audio": "audio", "text": "document"}.get(mime.split("/")[0], "")
    return {
        "n": name,
        "s": f.path,
        "d": f.dir,
        "e": ext,
        "m": mime,
        "c": cat or "other",
        "t": int(f.mtime),
        "u": to_url(f.path),
        "ud": to_url(f.dir, is_dir=True),
    }


def write_report(path, groups, meta):
    groups = sorted(groups, key=lambda g: (-(g[0].size * (len(g) - 1)), g[0].path.lower()))
    data = {"meta": meta, "groups": []}
    for i, g in enumerate(groups):
        g = sorted(g, key=lambda f: f.path.lower())
        data["groups"].append(
            {
                "id": i,
                "size": g[0].size,
                "dir": g[0].dir if meta["mode"] == "folder" else None,
                "files": [file_info(f) for f in g],
            }
        )
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    title = os.path.basename(meta["folder"].rstrip("\\/")) or meta["folder"]
    page = TEMPLATE.replace("__TITLE__", html.escape(title)).replace("__DATA__", payload)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(page)


# --------------------------------------------------------------------------- program


def interactive_setup(lang_given):
    """Ask for language, folder and mode when the script is started without arguments."""
    global LANG
    if not lang_given:
        answer = input(tr("lang_prompt", LANG)).strip().lower()
        if answer in ("en", "pl"):
            LANG = answer
    print("=" * 64)
    print(f"  {tr('app_title')}  v{VERSION}")
    print("=" * 64)
    folder = ""
    try:
        import tkinter as tk
        from tkinter import filedialog

        window = tk.Tk()
        window.withdraw()
        window.attributes("-topmost", True)
        print(tr("pick_folder"))
        folder = filedialog.askdirectory(title=tr("dialog_title")) or ""
        window.destroy()
    except Exception:
        pass
    if not folder:
        folder = input(tr("enter_path")).strip().strip('"').strip("'")
    print("\n" + tr("mode_header"))
    print(tr("mode_opt1"))
    print(tr("mode_opt2"))
    choice = input(tr("mode_choose")).strip()
    return folder, ("folder" if choice == "2" else "tree")


def build_parser():
    ap = argparse.ArgumentParser(description=tr("h_description"))
    ap.add_argument("folder", nargs="?", help=tr("h_folder"))
    ap.add_argument("--mode", choices=["tree", "folder"], default="tree", help=tr("h_mode"))
    ap.add_argument("--report", metavar="FILE", help=tr("h_report"))
    ap.add_argument("--threads", type=int, default=min(8, os.cpu_count() or 4), metavar="N", help=tr("h_threads"))
    ap.add_argument("--min-size", type=int, default=1, metavar="BYTES", help=tr("h_min_size"))
    ap.add_argument("--no-byte-compare", action="store_true", help=tr("h_no_byte"))
    ap.add_argument("--skip-hidden", action="store_true", help=tr("h_skip_hidden"))
    ap.add_argument("--cloud", action="store_true", help=tr("h_cloud"))
    ap.add_argument("--exclude", action="append", default=[], metavar="PATTERN", help=tr("h_exclude"))
    ap.add_argument("--no-open", action="store_true", help=tr("h_no_open"))
    ap.add_argument("--lang", choices=["en", "pl"], help=tr("h_lang"))
    return ap


def main():
    global LANG
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")

    # Pick the language first, so that --help is shown in that language too
    pre = argparse.ArgumentParser(add_help=False)
    pre.add_argument("--lang", choices=["en", "pl"])
    known, _ = pre.parse_known_args()
    LANG = known.lang or detect_language()

    opts = build_parser().parse_args()
    interactive = opts.folder is None
    if interactive:
        opts.folder, opts.mode = interactive_setup(bool(opts.lang))

    try:
        code = run(opts)
    except KeyboardInterrupt:
        print(tr("interrupted"))
        code = 130
    if interactive:
        input(tr("press_enter"))
    sys.exit(code)


def run(opts):
    global LANG
    if getattr(opts, "lang", None):
        LANG = opts.lang
    root = os.path.abspath(os.path.expanduser(opts.folder or ""))
    if not opts.folder or not os.path.isdir(root):
        print(tr("err_no_folder", opts.folder))
        return 2
    threads = max(1, opts.threads)
    errors = Errors()
    start = time.monotonic()
    print(f"\n{tr('lbl_folder')}{root}\n{tr('lbl_mode')}{tr('mode_' + opts.mode)}\n{tr('lbl_threads')}{threads}\n")

    files, cloud = scan(root, opts, errors)
    total_bytes = sum(f.size for f in files)
    line = tr("found", files=plural(len(files), "file"), size=fmt_size(total_bytes))
    if cloud:
        line += tr("cloud_skipped", files=plural(cloud, "file"))
    print("  " + line)

    # Stage 1: size (in 'folder' mode also the parent folder)
    buckets = {}
    for f in files:
        key = (f.dir, f.size) if opts.mode == "folder" else f.size
        buckets.setdefault(key, []).append(f)
    groups = [g for g in buckets.values() if len(g) > 1]
    stages = [{"key": "size", "files": sum(map(len, groups)), "groups": len(groups)}]
    print("  " + tr("stage1", cands=plural(stages[-1]["files"], "candidate"), groups=fmt_int(len(groups))))

    # Stage 2: quick checksum
    if groups:
        groups = hash_stage(groups, quick_hash, tr("stage2"), threads, errors, store_as="quick")
    stages.append({"key": "partial", "files": sum(map(len, groups)), "groups": len(groups)})

    # Stage 3: full checksum
    if groups:
        groups = hash_stage(groups, full_hash, tr("stage3"), threads, errors)
    stages.append({"key": "full", "files": sum(map(len, groups)), "groups": len(groups)})

    # Stage 4: byte-by-byte
    if opts.no_byte_compare:
        stages.append({"key": "bytes", "files": stages[-1]["files"], "groups": stages[-1]["groups"], "skipped": True})
    else:
        if groups:
            groups = byte_stage(groups, threads, errors)
        stages.append({"key": "bytes", "files": sum(map(len, groups)), "groups": len(groups)})

    elapsed = time.monotonic() - start
    redundant = sum(len(g) - 1 for g in groups)
    reclaim = sum(g[0].size * (len(g) - 1) for g in groups)

    now = dt.datetime.now()
    report_path = os.path.abspath(opts.report or f"{tr('report_name')}_{now:%Y%m%d_%H%M%S}.html")
    meta = {
        "id": secrets.token_hex(6),
        "version": VERSION,
        "folder": root,
        "mode": opts.mode,
        "time": int(time.time()),
        "secs": round(elapsed, 1),
        "files": len(files),
        "bytes": total_bytes,
        "stages": stages,
        "cloud": cloud,
        "errors": errors.items[:500],
        "errorCount": len(errors.items),
        "lang": LANG,
        "platform": detect_platform(),
    }
    write_report(report_path, groups, meta)

    print("\n" + "-" * 64)
    print(f"  {tr('sum_groups')}{fmt_int(len(groups))}")
    print(f"  {tr('sum_redundant')}{fmt_int(redundant)}")
    print(f"  {tr('sum_reclaim')}{fmt_size(reclaim)}")
    print(f"  {tr('sum_time')}{fmt_duration(elapsed)}")
    if errors.items:
        print(f"  {tr('sum_errors')}{fmt_int(len(errors.items))} {tr('sum_errors_note')}")
    print(f"  {tr('sum_report')}{report_path}")
    print("-" * 64)
    if not opts.no_open:
        try:
            webbrowser.open(Path(report_path).as_uri())
        except Exception:
            pass
    return 0


# --------------------------------------------------------------------------- HTML template

TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITLE__</title>
<style>
:root{
  --bg:#f4f5f7;--panel:#fff;--panel2:#f9fafb;--text:#1b1f24;--muted:#5f6b7a;--line:#e2e6eb;
  --accent:#2563eb;--accent-bg:#e8f0fe;--red:#c8312a;--red-bg:#fdecea;--green:#1a7f55;
  --shadow:0 1px 2px rgba(16,24,40,.06),0 1px 3px rgba(16,24,40,.08);
}
@media (prefers-color-scheme:dark){:root{
  --bg:#14171b;--panel:#1d2126;--panel2:#23282e;--text:#e7eaee;--muted:#9aa5b1;--line:#30363d;
  --accent:#6ea0ff;--accent-bg:#1f2d47;--red:#ff7b72;--red-bg:#3a1d1d;--green:#4cc38a;
  --shadow:0 1px 3px rgba(0,0,0,.4);
}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);font:14px/1.5 "Segoe UI",system-ui,-apple-system,sans-serif}
.wrap{max-width:1280px;margin:0 auto;padding:24px 20px 130px}
.top{display:flex;align-items:flex-start;gap:16px}
.top>div:first-child{flex:1;min-width:0}
h1{font-size:24px;margin:0 0 4px}
.sub{color:var(--muted);word-break:break-all}
.langs{display:flex;border:1px solid var(--line);border-radius:8px;overflow:hidden;flex:none}
.langs button{font:inherit;font-size:12.5px;font-weight:600;background:var(--panel);color:var(--muted);border:0;padding:5px 11px;cursor:pointer}
.langs button.on{background:var(--accent);color:#fff}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin:20px 0 12px}
.stat{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:12px 14px;box-shadow:var(--shadow)}
.stat b{display:block;font-size:22px;font-weight:600}
.stat span{color:var(--muted);font-size:12.5px}
.stat.hl b{color:var(--accent)}
.stages{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:4px 0 20px;font-size:12.5px;color:var(--muted)}
.stage{background:var(--panel);border:1px solid var(--line);border-radius:999px;padding:3px 10px}
.stage b{color:var(--text);font-weight:600}
.stage.off{opacity:.6}
.toolbar{position:sticky;top:0;z-index:5;background:var(--bg);padding:10px 0;display:flex;flex-wrap:wrap;gap:8px;align-items:center;border-bottom:1px solid var(--line);margin-bottom:16px}
input[type=search],select{font:inherit;color:var(--text);background:var(--panel);border:1px solid var(--line);border-radius:8px;padding:7px 10px}
input[type=search]{flex:1 1 240px;min-width:180px}
.btn{font:inherit;font-size:13px;color:var(--text);background:var(--panel);border:1px solid var(--line);border-radius:8px;padding:6px 11px;cursor:pointer;text-decoration:none;display:inline-flex;align-items:center;gap:6px;white-space:nowrap}
.btn:hover{border-color:var(--accent);color:var(--accent)}
.btn.primary{background:var(--accent);border-color:var(--accent);color:#fff}
.btn.primary:hover{filter:brightness(1.08);color:#fff}
.btn.danger{color:var(--red)}
.btn.danger:hover{border-color:var(--red)}
.btn.marked{background:var(--red-bg);border-color:var(--red);color:var(--red)}
.counter{color:var(--muted);font-size:12.5px;margin-left:auto}
.sep{width:1px;height:24px;background:var(--line)}
.list{display:grid;grid-template-columns:repeat(auto-fill,minmax(560px,1fr));gap:16px}
@media (max-width:640px){.list{grid-template-columns:1fr}}
.card{background:var(--panel);border:1px solid var(--line);border-radius:12px;box-shadow:var(--shadow);overflow:hidden;display:flex;flex-direction:column}
.c-head{display:flex;gap:12px;padding:14px 14px 10px;align-items:flex-start}
.thumb{width:56px;height:56px;flex:none;border-radius:8px;background:var(--panel2);border:1px solid var(--line);display:flex;align-items:center;justify-content:center;overflow:hidden;font-size:11px;font-weight:700;color:var(--muted);text-transform:uppercase}
.thumb img{width:100%;height:100%;object-fit:cover}
.c-title{min-width:0;flex:1}
.c-title h3{margin:0 0 6px;font-size:15px;font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.chips{display:flex;flex-wrap:wrap;gap:5px}
.chip{font-size:12px;background:var(--panel2);border:1px solid var(--line);border-radius:6px;padding:1px 7px;color:var(--muted);font-weight:400}
.chip b{color:var(--text);font-weight:600}
.chip.gain{background:var(--accent-bg);border-color:transparent;color:var(--accent)}
.chip.mk{background:var(--red-bg);border-color:transparent;color:var(--red)}
.c-dir{font-size:12px;color:var(--muted);margin-top:6px;word-break:break-all}
.tabs{display:flex;gap:2px;padding:0 10px;border-bottom:1px solid var(--line);overflow-x:auto;scrollbar-width:thin}
.tab{font:inherit;font-size:12.5px;background:none;border:0;border-bottom:2px solid transparent;color:var(--muted);padding:7px 10px 6px;cursor:pointer;max-width:220px;display:flex;flex-direction:column;align-items:flex-start;text-align:left}
.tab:hover{color:var(--text)}
.tab.on{color:var(--accent);border-bottom-color:var(--accent)}
.tab .tn,.tab .td{max-width:200px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.tab .tn{font-weight:600}
.tab .td{font-size:11px;opacity:.8}
.tab.del .tn{text-decoration:line-through;color:var(--red)}
.tab.del .tn::before{content:"🗑 ";text-decoration:none}
.detail{padding:12px 14px 14px;display:flex;gap:14px;flex:1}
.preview{flex:none;width:170px;max-height:170px;border-radius:8px;border:1px solid var(--line);background:var(--panel2);object-fit:contain;display:block}
video.preview{width:240px}
.d-right{min-width:0;flex:1;display:flex;flex-direction:column}
dl{display:grid;grid-template-columns:auto 1fr;gap:3px 12px;margin:0 0 12px;font-size:13px}
dt{color:var(--muted)}
dd{margin:0;min-width:0;word-break:break-all}
.mono{font-family:Consolas,"Cascadia Mono",ui-monospace,Menlo,monospace;font-size:12.5px}
.actions{display:flex;flex-wrap:wrap;gap:6px;margin-top:auto}
.st-del{color:var(--red);font-weight:600}
.st-keep{color:var(--green);font-weight:600}
.more{grid-column:1/-1;text-align:center;color:var(--muted);padding:20px}
.empty{grid-column:1/-1;text-align:center;padding:60px 20px;color:var(--muted);background:var(--panel);border:1px dashed var(--line);border-radius:12px}
.empty b{display:block;font-size:18px;color:var(--text);margin-bottom:4px}
.bottom{position:fixed;left:0;right:0;bottom:0;background:var(--panel);border-top:1px solid var(--line);box-shadow:0 -4px 16px rgba(0,0,0,.08);padding:10px 20px;display:none;z-index:10}
.bottom.show{display:block}
.bottom-in{max-width:1280px;margin:0 auto;display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.bottom .info{font-weight:600;color:var(--red);margin-right:auto}
.bottom .help{flex-basis:100%;font-size:12px;color:var(--muted)}
.bottom .help code{font-family:Consolas,ui-monospace,Menlo,monospace;background:var(--panel2);border:1px solid var(--line);border-radius:4px;padding:0 4px}
details.errors{margin-top:28px;background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:10px 14px}
details.errors summary{cursor:pointer;font-weight:600}
details.errors li{word-break:break-all;font-size:12.5px;margin:2px 0}
.toast{position:fixed;left:50%;bottom:100px;transform:translateX(-50%);background:var(--text);color:var(--panel);padding:8px 14px;border-radius:8px;font-size:13px;opacity:0;transition:opacity .2s;pointer-events:none;z-index:20}
.toast.on{opacity:1}
@media (max-width:560px){.detail{flex-direction:column}.preview,video.preview{width:100%;max-height:240px}}
</style>
</head>
<body>
<div class="wrap">
  <div class="top">
    <div><h1 id="title"></h1><div class="sub" id="subtitle"></div></div>
    <div class="langs"><button data-lang="pl">PL</button><button data-lang="en">EN</button></div>
  </div>
  <div class="stats" id="stats"></div>
  <div class="stages" id="stages"></div>

  <div class="toolbar">
    <input type="search" id="search">
    <select id="fType"></select>
    <select id="fExt"></select>
    <select id="fMarked"></select>
    <select id="sort"></select>
    <span class="sep"></span>
    <select id="keep"></select>
    <button class="btn" id="autoBtn"></button>
    <span class="counter" id="counter"></span>
  </div>

  <div class="list" id="list"></div>
  <div id="errorsBox"></div>
</div>

<div class="bottom" id="bottom"><div class="bottom-in">
  <span class="info" id="bottomInfo"></span>
  <button class="btn primary" id="dlScript"></button>
  <button class="btn" id="copyList"></button>
  <button class="btn danger" id="clearAll"></button>
  <span class="help" id="bottomHelp"></span>
</div></div>
<div class="toast" id="toast"></div>

<script type="application/json" id="data">__DATA__</script>
<script>
(function(){
"use strict";
const D = JSON.parse(document.getElementById('data').textContent);
const M = D.meta, G = D.groups;
const $ = id => document.getElementById(id);
const IMAGES = new Set(['.jpg','.jpeg','.jpe','.jfif','.png','.gif','.bmp','.webp','.svg','.ico','.avif']);
const VIDEOS = new Set(['.mp4','.m4v','.webm','.ogv','.mov']);
const AUDIOS = new Set(['.mp3','.wav','.ogg','.oga','.m4a','.flac','.opus','.aac']);
const IS_WIN = M.platform === 'windows';
const SCRIPT_EXT = IS_WIN ? '.ps1' : '.sh';

// ------------------------------------------------------------------ translations
const T = {
  pl: {
    title: 'Raport duplikatów', mode: 'tryb', modeTree: 'w całym drzewie folderów', modeFolder: 'każdy folder osobno',
    stScanned: s => `przeskanowane pliki (${s})`, stGroups: 'grupy duplikatów', stRedundant: 'zbędne kopie',
    stReclaim: 'do odzyskania', stTime: 'czas wyszukiwania',
    stage: 'Etap', skipped: 'pominięty',
    stageNames: {size: 'Rozmiar', partial: 'Szybka suma (początek i koniec)', full: 'Pełna suma BLAKE2b', bytes: 'Bajt po bajcie'},
    cloud: n => `Pominięto ${P(n, 'file')} tylko w chmurze`,
    search: 'Szukaj w nazwach i ścieżkach…', allTypes: 'Wszystkie typy', allExt: 'Wszystkie rozszerzenia', noExt: '(brak)',
    marked: [['', 'Wszystkie grupy'], ['y', 'Z oznaczonymi plikami'], ['n', 'Bez oznaczeń']],
    sort: [['waste', 'Sortuj: do odzyskania ↓'], ['size', 'Sortuj: rozmiar pliku ↓'], ['copies', 'Sortuj: liczba kopii ↓'], ['name', 'Sortuj: nazwa A→Z'], ['date', 'Sortuj: najnowsze ↓']],
    keep: [['old', 'Zostaw najstarszą'], ['new', 'Zostaw najnowszą'], ['short', 'Zostaw najkrótszą ścieżkę'], ['first', 'Zostaw pierwszą alfabetycznie']],
    keepTitle: 'Którą kopię zostawić w każdej grupie',
    auto: 'Oznacz resztę w widocznych', autoTitle: 'Oznacza do usunięcia pozostałe kopie we wszystkich widocznych (przefiltrowanych) grupach',
    counter: (v, a) => v === a ? P(a, 'group') : `${num(v)} z ${num(a)} ${a === 1 ? 'grupy' : 'grup'}`,
    gain: s => `do odzyskania ${s}`, markedChip: n => `oznaczono ${n}`,
    f: {name: 'Nazwa', path: 'Ścieżka', size: 'Rozmiar', type: 'Typ', ext: 'Rozszerzenie', mod: 'Zmodyfikowano', status: 'Status'},
    bytes: n => `${num(n)} ${n === 1 ? 'bajt' : (n % 10 >= 2 && n % 10 <= 4 && (n % 100 < 10 || n % 100 >= 20)) ? 'bajty' : 'bajtów'}`,
    stDel: 'oznaczony do usunięcia', stKeep: 'zachowany',
    open: 'Otwórz plik', folder: 'Pokaż folder', copy: 'Kopiuj ścieżkę', mark: 'Oznacz do usunięcia', unmark: 'Cofnij oznaczenie',
    only: 'Zachowaj tylko tę', onlyTitle: 'Oznacza do usunięcia wszystkie pozostałe kopie z tej grupy',
    loading: (a, b) => `Wczytywanie… (${num(a)} z ${num(b)})`,
    noRes: 'Brak wyników', noResHint: 'Zmień filtry lub wyszukiwaną frazę.',
    noDup: 'Nie znaleziono duplikatów 🎉', noDupHint: 'Wszystkie pliki w tym folderze są unikalne.',
    tCopied: 'Skopiowano ścieżkę', tKeepOne: 'Co najmniej jedna kopia w grupie musi zostać zachowana',
    tMarked: (n, g) => `Oznaczono ${P(n, 'file')} w ${num(g)} ${g === 1 ? 'grupie' : 'grupach'}`,
    tCopiedList: n => `Skopiowano ${P(n, 'file')}`,
    bottom: (n, s) => `Oznaczono do usunięcia: ${P(n, 'file')} · ${s}`,
    download: e => `Pobierz skrypt usuwania (${e})`, copyList: 'Kopiuj listę ścieżek', clear: 'Wyczyść oznaczenia',
    confirmClear: 'Wyczyścić wszystkie oznaczenia?',
    helpWin: 'Skrypt PowerShell przenosi oznaczone pliki do Kosza (można je przywrócić). Przed usunięciem sprawdza, czy zachowywana kopia istnieje i ma identyczną zawartość. Uruchom: prawy przycisk myszy → „Uruchom za pomocą programu PowerShell”.',
    helpNix: f => `Skrypt bash przenosi oznaczone pliki do Kosza (można je przywrócić). Przed usunięciem sprawdza, czy zachowywana kopia istnieje i ma identyczną zawartość. Uruchom w terminalu: <code>bash ${f}</code>`,
    errors: n => `Nie udało się odczytać: ${P(n, 'item')}`, more: n => `… i ${num(n)} więcej`,
    cat: {image: 'Obraz', video: 'Wideo', audio: 'Audio', document: 'Dokument', archive: 'Archiwum', program: 'Program', code: 'Kod', other: 'Inne'},
    scriptName: 'usun_duplikaty',
    forms: {file: ['plik', 'pliki', 'plików'], copy: ['kopia', 'kopie', 'kopii'], group: ['grupa', 'grupy', 'grup'],
            name: ['inna nazwa', 'inne nazwy', 'innych nazw'], cand: ['kandydat', 'kandydatów', 'kandydatów'],
            item: ['plik lub folder', 'pliki lub foldery', 'plików lub folderów']},
    s: {
      header: 'Skrypt wygenerowany przez raport duplikatów', scanned: 'Przeszukany folder',
      purpose: 'Przenosi oznaczone duplikaty do Kosza (można je stamtąd przywrócić).',
      safety: 'Przed każdym usunięciem sprawdza, czy zachowywana kopia nadal istnieje i ma identyczną zawartość.',
      runWin: 'Uruchomienie: prawy przycisk myszy na pliku -> "Uruchom za pomocą programu PowerShell"',
      runWin2: 'albo w konsoli: powershell -ExecutionPolicy Bypass -File',
      runNix: 'Uruchomienie w terminalu: bash',
      checkVar: '0/$false = szybciej: porównuje tylko rozmiar, bez sprawdzania zawartości',
      count: 'Plików do przeniesienia do Kosza', prompt: 'Wpisz TAK, aby kontynuować', yes: 'TAK',
      cancelled: 'Anulowano. Nic nie zostało usunięte.', pressEnter: 'Naciśnij Enter, aby zamknąć',
      missing: 'Brak pliku, pominięto', keepMissing: 'Brak zachowywanej kopii, NIE usunięto',
      sizeChanged: 'Zmienił się rozmiar, NIE usunięto', contentDiff: 'Zawartość się różni, NIE usunięto',
      trashed: 'Do Kosza', error: 'Błąd', summary1: 'Przeniesiono do Kosza', summary2: 'pominięto',
      fallback: 'Nie znaleziono narzędzia Kosza - pliki przeniesiono do folderu',
    },
  },
  en: {
    title: 'Duplicate report', mode: 'mode', modeTree: 'whole folder tree', modeFolder: 'each folder separately',
    stScanned: s => `files scanned (${s})`, stGroups: 'duplicate groups', stRedundant: 'redundant copies',
    stReclaim: 'space to reclaim', stTime: 'scan time',
    stage: 'Stage', skipped: 'skipped',
    stageNames: {size: 'Size', partial: 'Quick checksum (start and end)', full: 'Full BLAKE2b checksum', bytes: 'Byte-by-byte'},
    cloud: n => `Skipped ${P(n, 'file')} available only in the cloud`,
    search: 'Search names and paths…', allTypes: 'All types', allExt: 'All extensions', noExt: '(none)',
    marked: [['', 'All groups'], ['y', 'With marked files'], ['n', 'Without marks']],
    sort: [['waste', 'Sort: space to reclaim ↓'], ['size', 'Sort: file size ↓'], ['copies', 'Sort: number of copies ↓'], ['name', 'Sort: name A→Z'], ['date', 'Sort: newest ↓']],
    keep: [['old', 'Keep the oldest'], ['new', 'Keep the newest'], ['short', 'Keep the shortest path'], ['first', 'Keep the first alphabetically']],
    keepTitle: 'Which copy to keep in every group',
    auto: 'Mark the rest in visible groups', autoTitle: 'Marks the other copies for deletion in all visible (filtered) groups',
    counter: (v, a) => v === a ? P(a, 'group') : `${num(v)} of ${P(a, 'group')}`,
    gain: s => `reclaim ${s}`, markedChip: n => `${num(n)} marked`,
    f: {name: 'Name', path: 'Path', size: 'Size', type: 'Type', ext: 'Extension', mod: 'Modified', status: 'Status'},
    bytes: n => `${num(n)} ${n === 1 ? 'byte' : 'bytes'}`,
    stDel: 'marked for deletion', stKeep: 'kept',
    open: 'Open file', folder: 'Show folder', copy: 'Copy path', mark: 'Mark for deletion', unmark: 'Unmark',
    only: 'Keep only this one', onlyTitle: 'Marks all other copies in this group for deletion',
    loading: (a, b) => `Loading… (${num(a)} of ${num(b)})`,
    noRes: 'No results', noResHint: 'Change the filters or the search phrase.',
    noDup: 'No duplicates found 🎉', noDupHint: 'All files in this folder are unique.',
    tCopied: 'Path copied', tKeepOne: 'At least one copy in a group has to be kept',
    tMarked: (n, g) => `Marked ${P(n, 'file')} in ${P(g, 'group')}`,
    tCopiedList: n => `Copied ${P(n, 'file')}`,
    bottom: (n, s) => `Marked for deletion: ${P(n, 'file')} · ${s}`,
    download: e => `Download deletion script (${e})`, copyList: 'Copy list of paths', clear: 'Clear marks',
    confirmClear: 'Clear all marks?',
    helpWin: 'The PowerShell script moves the marked files to the Recycle Bin (they can be restored). Before deleting it checks that the kept copy exists and has identical content. Run it: right-click → "Run with PowerShell".',
    helpNix: f => `The bash script moves the marked files to the Trash (they can be restored). Before deleting it checks that the kept copy exists and has identical content. Run it in a terminal: <code>bash ${f}</code>`,
    errors: n => `Could not read ${P(n, 'item')}`, more: n => `… and ${num(n)} more`,
    cat: {image: 'Image', video: 'Video', audio: 'Audio', document: 'Document', archive: 'Archive', program: 'Program', code: 'Code', other: 'Other'},
    scriptName: 'delete_duplicates',
    forms: {file: ['file', 'files'], copy: ['copy', 'copies'], group: ['group', 'groups'],
            name: ['other name', 'other names'], cand: ['candidate', 'candidates'], item: ['file or folder', 'files or folders']},
    s: {
      header: 'Script generated by the duplicate report', scanned: 'Scanned folder',
      purpose: 'Moves the marked duplicates to the Trash / Recycle Bin (they can be restored from there).',
      safety: 'Before every deletion it checks that the kept copy still exists and has identical content.',
      runWin: 'Run it: right-click the file -> "Run with PowerShell"',
      runWin2: 'or in a console: powershell -ExecutionPolicy Bypass -File',
      runNix: 'Run it in a terminal: bash',
      checkVar: '0/$false = faster: compares sizes only, without checking the content',
      count: 'Files to move to the Trash', prompt: 'Type YES to continue', yes: 'YES',
      cancelled: 'Cancelled. Nothing was deleted.', pressEnter: 'Press Enter to close',
      missing: 'File missing, skipped', keepMissing: 'Kept copy missing, NOT deleted',
      sizeChanged: 'Size changed, NOT deleted', contentDiff: 'Content differs, NOT deleted',
      trashed: 'Trashed', error: 'Error', summary1: 'Moved to the Trash', summary2: 'skipped',
      fallback: 'No trash tool found - files were moved to the folder',
    },
  },
};

let L = 'en';
try { const s = localStorage.getItem('duplicates-lang'); L = (s === 'pl' || s === 'en') ? s : (M.lang === 'pl' ? 'pl' : 'en'); }
catch (e) { L = M.lang === 'pl' ? 'pl' : 'en'; }
const t = k => T[L][k];
const LOC = () => L === 'pl' ? 'pl-PL' : 'en-US';
const num = n => n.toLocaleString(LOC());
function P(n, key) {
  const f = T[L].forms[key];
  let form;
  if (L === 'pl') form = n === 1 ? f[0] : (n % 10 >= 2 && n % 10 <= 4 && (n % 100 < 10 || n % 100 >= 20)) ? f[1] : f[2];
  else form = n === 1 ? f[0] : f[1];
  return num(n) + ' ' + form;
}
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fmt = b => { const u = ['B','KB','MB','GB','TB']; let i = 0; while (b >= 1024 && i < u.length - 1) { b /= 1024; i++; }
  return i === 0 ? b + ' B' : b.toLocaleString(LOC(), {minimumFractionDigits: b < 100 ? 1 : 0, maximumFractionDigits: b < 10 ? 2 : 1}) + ' ' + u[i]; };
const date = s => new Date(s * 1000).toLocaleString(LOC(), {dateStyle: 'medium', timeStyle: 'short'});
const sepRe = IS_WIN ? /\\/ : /\//;
const SEP = IS_WIN ? '\\' : '/';
const shortDir = d => { const p = d.split(sepRe).filter(Boolean); return p.length > 2 ? '…' + SEP + p.slice(-2).join(SEP) : d; };

// ------------------------------------------------------------------ data preparation
for (const g of G) {
  g.waste = g.size * (g.files.length - 1);
  g.search = g.files.map(f => (f.n + ' ' + f.s).toLowerCase()).join('\n');
  g.exts = new Set(g.files.map(f => f.e || '-'));
  g.cats = new Set(g.files.map(f => f.c));
  g.newest = Math.max(...g.files.map(f => f.t));
  g.files.forEach((f, i) => { f.i = i; });
}

// ------------------------------------------------------------------ state (marks are remembered in the browser)
const STORE = 'duplicates-' + M.id;
const marks = new Set();
try { (JSON.parse(localStorage.getItem(STORE)) || []).forEach(x => marks.add(x)); } catch (e) {}
const save = () => { try { localStorage.setItem(STORE, JSON.stringify([...marks])); } catch (e) {} };
const activeTab = new Map();
const key = (g, i) => g.id + ':' + i;
const markedIn = g => g.files.filter(f => marks.has(key(g, f.i)));

// ------------------------------------------------------------------ header & toolbar
function renderHeader() {
  document.documentElement.lang = L;
  document.querySelectorAll('.langs button').forEach(b => b.classList.toggle('on', b.dataset.lang === L));
  $('title').textContent = t('title');
  $('subtitle').innerHTML = esc(M.folder) + ' &nbsp;·&nbsp; ' + t('mode') + ': <b>' +
    (M.mode === 'folder' ? t('modeFolder') : t('modeTree')) + '</b> &nbsp;·&nbsp; ' + esc(date(M.time));
  const redundant = G.reduce((s, g) => s + g.files.length - 1, 0);
  const reclaim = G.reduce((s, g) => s + g.waste, 0);
  const secs = M.secs < 60 ? M.secs.toLocaleString(LOC()) + ' s' : Math.floor(M.secs / 60) + ' min ' + Math.round(M.secs % 60) + ' s';
  $('stats').innerHTML = [
    [num(M.files), t('stScanned')(fmt(M.bytes))], [num(G.length), t('stGroups')], [num(redundant), t('stRedundant')],
    [fmt(reclaim), t('stReclaim'), 'hl'], [secs, t('stTime')],
  ].map(([v, l, c]) => `<div class="stat ${c || ''}"><b>${v}</b><span>${l}</span></div>`).join('');
  $('stages').innerHTML = M.stages.map((s, i) =>
    `<span class="stage ${s.skipped ? 'off' : ''}">${t('stage')} ${i + 1} · ${esc(t('stageNames')[s.key])}` +
    (s.skipped ? ` (${t('skipped')})` : `: <b>${P(s.files, 'cand')}</b>`) + '</span>'
  ).join('<span>→</span>') + (M.cloud ? `<span class="stage">${t('cloud')(M.cloud)}</span>` : '');
}

const catCount = new Map(), extCount = new Map();
for (const g of G) {
  g.cats.forEach(c => catCount.set(c, (catCount.get(c) || 0) + 1));
  g.exts.forEach(e => extCount.set(e, (extCount.get(e) || 0) + 1));
}
function fillSelect(id, items) {
  const el = $(id), old = el.value;
  el.innerHTML = items.map(([v, l]) => `<option value="${esc(v)}">${esc(l)}</option>`).join('');
  if ([...el.options].some(o => o.value === old)) el.value = old;
}
function renderToolbar() {
  $('search').placeholder = t('search');
  const byCount = m => [...m].sort((a, b) => b[1] - a[1]);
  fillSelect('fType', [['', t('allTypes')], ...byCount(catCount).map(([c, n]) => [c, `${t('cat')[c] || c} (${n})`])]);
  fillSelect('fExt', [['', t('allExt')], ...byCount(extCount).map(([e, n]) => [e, `${e === '-' ? t('noExt') : e} (${n})`])]);
  fillSelect('fMarked', t('marked'));
  fillSelect('sort', t('sort'));
  fillSelect('keep', t('keep'));
  $('keep').title = t('keepTitle');
  $('autoBtn').textContent = t('auto');
  $('autoBtn').title = t('autoTitle');
  $('dlScript').textContent = t('download')(SCRIPT_EXT);
  $('copyList').textContent = t('copyList');
  $('clearAll').textContent = t('clear');
  $('bottomHelp').innerHTML = IS_WIN ? esc(t('helpWin')) : t('helpNix')(t('scriptName') + '.sh');
}

// ------------------------------------------------------------------ filtering & lazy rendering
let visible = [], rendered = 0;
const BATCH = 40;

function applyFilter() {
  const q = $('search').value.trim().toLowerCase();
  const cat = $('fType').value, ext = $('fExt').value, fm = $('fMarked').value, s = $('sort').value;
  visible = G.filter(g => (!q || g.search.includes(q)) && (!cat || g.cats.has(cat)) && (!ext || g.exts.has(ext)) &&
    (!fm || (fm === 'y') === (markedIn(g).length > 0)));
  const cmp = {
    waste: (a, b) => b.waste - a.waste || b.size - a.size,
    size: (a, b) => b.size - a.size,
    copies: (a, b) => b.files.length - a.files.length || b.waste - a.waste,
    name: (a, b) => a.files[0].n.localeCompare(b.files[0].n, LOC()),
    date: (a, b) => b.newest - a.newest,
  }[s] || ((a, b) => b.waste - a.waste);
  visible.sort(cmp);
  $('counter').textContent = t('counter')(visible.length, G.length);
  $('list').innerHTML = '';
  rendered = 0;
  renderMore();
}

function cardHtml(g) {
  const a = activeTab.get(g.id) || 0;
  const f0 = g.files[0], f = g.files[a];
  const names = new Set(g.files.map(x => x.n));
  const nMarked = markedIn(g).length;
  const img = g.files.find(x => IMAGES.has(x.e));
  const thumb = img ? `<img src="${esc(img.u)}" loading="lazy" alt="" onerror="this.style.display='none'">`
                    : esc((f0.e || '').slice(1, 5) || '—');
  const tabs = g.files.map(x => `<button class="tab ${x.i === a ? 'on' : ''} ${marks.has(key(g, x.i)) ? 'del' : ''}" data-a="tab" data-i="${x.i}" title="${esc(x.s)}">
      <span class="tn">${esc(x.n)}</span><span class="td">${g.dir ? esc(date(x.t)) : esc(shortDir(x.d))}</span></button>`).join('');
  const isDel = marks.has(key(g, f.i));
  let preview = '';
  if (IMAGES.has(f.e)) preview = `<a href="${esc(f.u)}" target="_blank"><img class="preview" src="${esc(f.u)}" loading="lazy" alt="" onerror="this.parentNode.remove()"></a>`;
  else if (VIDEOS.has(f.e)) preview = `<video class="preview" src="${esc(f.u)}" controls preload="metadata" onerror="this.remove()"></video>`;
  const audio = AUDIOS.has(f.e) ? `<audio src="${esc(f.u)}" controls preload="none" style="width:100%;margin-bottom:10px"></audio>` : '';
  const F = t('f');
  return `<article class="card" data-g="${g.id}">
    <header class="c-head">
      <div class="thumb">${thumb}</div>
      <div class="c-title">
        <h3 title="${esc(f0.n)}">${esc(f0.n)}${names.size > 1 ? ` <span class="chip">+${P(names.size - 1, 'name')}</span>` : ''}</h3>
        <div class="chips">
          <span class="chip"><b>${fmt(g.size)}</b></span>
          <span class="chip">${esc([...g.cats].map(c => t('cat')[c] || c).join(', '))}</span>
          <span class="chip">${esc([...g.exts].map(e => e === '-' ? t('noExt') : e).join(', '))}</span>
          <span class="chip">${P(g.files.length, 'copy')}</span>
          <span class="chip gain">${t('gain')(fmt(g.waste))}</span>
          ${nMarked ? `<span class="chip mk">${t('markedChip')(nMarked)}</span>` : ''}
        </div>
        ${g.dir ? `<div class="c-dir">📁 ${esc(g.dir)}</div>` : ''}
      </div>
    </header>
    <nav class="tabs">${tabs}</nav>
    <section class="detail">
      ${preview}
      <div class="d-right">
        ${audio}
        <dl>
          <dt>${F.name}</dt><dd><b>${esc(f.n)}</b></dd>
          <dt>${F.path}</dt><dd class="mono">${esc(f.s)}</dd>
          <dt>${F.size}</dt><dd>${fmt(g.size)} <span style="color:var(--muted)">(${t('bytes')(g.size)})</span></dd>
          <dt>${F.type}</dt><dd>${esc(t('cat')[f.c] || f.c)}${f.m ? ' · <span class="mono">' + esc(f.m) + '</span>' : ''}</dd>
          <dt>${F.ext}</dt><dd>${esc(f.e || t('noExt'))}</dd>
          <dt>${F.mod}</dt><dd>${esc(date(f.t))}</dd>
          <dt>${F.status}</dt><dd>${isDel ? `<span class="st-del">${t('stDel')}</span>` : `<span class="st-keep">${t('stKeep')}</span>`}</dd>
        </dl>
        <div class="actions">
          <a class="btn" href="${esc(f.u)}" target="_blank">${t('open')}</a>
          <a class="btn" href="${esc(f.ud)}" target="_blank">${t('folder')}</a>
          <button class="btn" data-a="copy">${t('copy')}</button>
          <button class="btn ${isDel ? 'marked' : 'danger'}" data-a="mark">${isDel ? t('unmark') : t('mark')}</button>
          <button class="btn" data-a="only" title="${esc(t('onlyTitle'))}">${t('only')}</button>
        </div>
      </div>
    </section>
  </article>`;
}

function renderMore() {
  const list = $('list');
  const old = list.querySelector('.more'); if (old) old.remove();
  if (!visible.length) {
    list.innerHTML = G.length ? `<div class="empty"><b>${t('noRes')}</b>${t('noResHint')}</div>`
                              : `<div class="empty"><b>${t('noDup')}</b>${t('noDupHint')}</div>`;
    return;
  }
  const end = Math.min(rendered + BATCH, visible.length);
  list.insertAdjacentHTML('beforeend', visible.slice(rendered, end).map(cardHtml).join(''));
  rendered = end;
  if (rendered < visible.length) {
    list.insertAdjacentHTML('beforeend', `<div class="more">${t('loading')(rendered, visible.length)}</div>`);
    observer.observe(list.querySelector('.more'));
  }
}
const observer = new IntersectionObserver(es => { if (es.some(x => x.isIntersecting)) { observer.disconnect(); renderMore(); } }, {rootMargin: '600px'});

function refreshCard(g) {
  const el = document.querySelector(`.card[data-g="${g.id}"]`);
  if (el) el.outerHTML = cardHtml(g);
  updateBottom();
}

// ------------------------------------------------------------------ actions
function toast(text) { const el = $('toast'); el.textContent = text; el.classList.add('on'); clearTimeout(toast.h); toast.h = setTimeout(() => el.classList.remove('on'), 2200); }
async function copyText(text) {
  try { await navigator.clipboard.writeText(text); }
  catch (e) { const ta = document.createElement('textarea'); ta.value = text; document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove(); }
}

$('list').addEventListener('click', e => {
  const b = e.target.closest('[data-a]'); if (!b) return;
  const g = G[+b.closest('.card').dataset.g];
  const f = g.files[activeTab.get(g.id) || 0];
  switch (b.dataset.a) {
    case 'tab': activeTab.set(g.id, +b.dataset.i); refreshCard(g); break;
    case 'copy': copyText(f.s).then(() => toast(t('tCopied'))); break;
    case 'mark': {
      const k = key(g, f.i);
      if (marks.has(k)) marks.delete(k);
      else {
        if (markedIn(g).length >= g.files.length - 1) { toast(t('tKeepOne')); return; }
        marks.add(k);
      }
      save(); refreshCard(g); break;
    }
    case 'only':
      g.files.forEach(x => x.i === f.i ? marks.delete(key(g, x.i)) : marks.add(key(g, x.i)));
      save(); refreshCard(g); break;
  }
});

function copyToKeep(g, rule) {
  const cmp = {
    old: (a, b) => a.t - b.t,
    new: (a, b) => b.t - a.t,
    short: (a, b) => a.s.length - b.s.length || a.s.localeCompare(b.s),
    first: (a, b) => a.s.localeCompare(b.s, LOC()),
  }[rule];
  return [...g.files].sort(cmp)[0];
}
$('autoBtn').addEventListener('click', () => {
  const rule = $('keep').value; let n = 0;
  for (const g of visible) {
    const keep = copyToKeep(g, rule);
    g.files.forEach(x => { const k = key(g, x.i); if (x === keep) marks.delete(k); else { marks.add(k); n++; } });
  }
  save(); applyFilter(); updateBottom();
  toast(t('tMarked')(n, visible.length));
});

function selection() {
  const out = [];
  for (const g of G) {
    const del = markedIn(g); if (!del.length) continue;
    const keep = g.files.find(x => !marks.has(key(g, x.i)));
    if (!keep) continue;   // never delete every copy
    for (const f of del) out.push({del: f.s, keep: keep.s, size: g.size});
  }
  return out;
}
function updateBottom() {
  const sel = selection();
  $('bottom').classList.toggle('show', sel.length > 0);
  $('bottomInfo').textContent = t('bottom')(sel.length, fmt(sel.reduce((s, x) => s + x.size, 0)));
}
$('clearAll').addEventListener('click', () => {
  if (!confirm(t('confirmClear'))) return;
  marks.clear(); save(); applyFilter(); updateBottom();
});
$('copyList').addEventListener('click', () => {
  const sel = selection();
  copyText(sel.map(x => x.del).join(IS_WIN ? '\r\n' : '\n')).then(() => toast(t('tCopiedList')(sel.length)));
});

// ------------------------------------------------------------------ deletion scripts
const oneLine = s => s.replace(/[\r\n]+/g, ' ');

function buildPowerShell(sel) {
  const S = t('s');
  // PowerShell treats typographic single quotes as quotes too - double all of them
  const q = s => "'" + s.replace(/['\u2018\u2019\u201A\u201B]/g, m => m + m) + "'";
  const lines = [
    '# ' + S.header + ' (' + date(Date.now() / 1000) + ')',
    '# ' + S.scanned + ': ' + oneLine(M.folder),
    '#',
    '# ' + S.purpose,
    '# ' + S.safety,
    '#',
    '# ' + S.runWin,
    '#   ' + S.runWin2 + ' ".\\' + t('scriptName') + '.ps1"',
    '',
    '$CheckContent = $true   # ' + S.checkVar,
    '',
    'Add-Type -AssemblyName Microsoft.VisualBasic',
    '$items = @(',
    ...sel.map(x => '  @{ Delete = ' + q(x.del) + '; Keep = ' + q(x.keep) + '; Size = ' + x.size + ' }'),
    ')',
    '',
    'Write-Host ""',
    'Write-Host "' + S.count + ': $($items.Count)"',
    '$answer = Read-Host "' + S.prompt + '"',
    "if ($answer -ne '" + S.yes + "') { Write-Host '" + S.cancelled + "'; Read-Host '" + S.pressEnter + "'; exit }",
    '',
    '$hashes = @{}',
    'function Get-CachedHash($p) { if (-not $hashes.ContainsKey($p)) { $hashes[$p] = (Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash }; return $hashes[$p] }',
    '',
    '$ok = 0; $skipped = 0',
    'foreach ($p in $items) {',
    '  try {',
    '    if (-not (Test-Path -LiteralPath $p.Delete -PathType Leaf)) { Write-Warning "' + S.missing + ': $($p.Delete)"; $skipped++; continue }',
    '    if (-not (Test-Path -LiteralPath $p.Keep -PathType Leaf)) { Write-Warning "' + S.keepMissing + ': $($p.Delete)"; $skipped++; continue }',
    '    $d = Get-Item -LiteralPath $p.Delete -Force; $k = Get-Item -LiteralPath $p.Keep -Force',
    '    if ($d.Length -ne $p.Size -or $k.Length -ne $p.Size) { Write-Warning "' + S.sizeChanged + ': $($p.Delete)"; $skipped++; continue }',
    '    if ($CheckContent -and ((Get-CachedHash $p.Delete) -ne (Get-CachedHash $p.Keep))) { Write-Warning "' + S.contentDiff + ': $($p.Delete)"; $skipped++; continue }',
    "    [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($p.Delete, 'OnlyErrorDialogs', 'SendToRecycleBin')",
    '    Write-Host "' + S.trashed + ': $($p.Delete)"',
    '    $ok++',
    '  } catch {',
    '    Write-Warning "' + S.error + ': $($p.Delete) - $($_.Exception.Message)"; $skipped++',
    '  }',
    '}',
    'Write-Host ""',
    'Write-Host "' + S.summary1 + ': $ok, ' + S.summary2 + ': $skipped"',
    "Read-Host '" + S.pressEnter + "'",
  ];
  return '\uFEFF' + lines.join('\r\n') + '\r\n';   // UTF-8 BOM: Windows PowerShell 5.1 needs it for non-ASCII paths
}

function buildBash(sel) {
  const S = t('s');
  const q = s => "'" + s.replace(/'/g, "'\\''") + "'";
  const name = t('scriptName') + '.sh';
  const lines = [
    '#!/usr/bin/env bash',
    '# ' + S.header + ' (' + date(Date.now() / 1000) + ')',
    '# ' + S.scanned + ': ' + oneLine(M.folder),
    '#',
    '# ' + S.purpose,
    '# ' + S.safety,
    '#',
    '# ' + S.runNix + ' ' + name,
    '',
    'CHECK_CONTENT=1   # ' + S.checkVar,
    '',
    'DELETE=(',
    ...sel.map(x => '  ' + q(x.del)),
    ')',
    'KEEP=(',
    ...sel.map(x => '  ' + q(x.keep)),
    ')',
    'SIZE=(',
    ...sel.map(x => '  ' + x.size),
    ')',
    '',
    '# File size: GNU stat (Linux) or BSD stat (macOS)',
    'fsize() { stat -c %s "$1" 2>/dev/null || stat -f %z "$1" 2>/dev/null; }',
    '',
    'FALLBACK_DIR="$HOME/duplicates_trash_$(date +%Y%m%d_%H%M%S)"',
    'FALLBACK_USED=""',
    '',
    '# Move one file to the Trash; if no trash tool is available, move it to FALLBACK_DIR',
    'to_trash() {',
    '  local f="$1"',
    '  if [ "$(uname)" = "Darwin" ]; then',
    '    if [ -x /usr/bin/trash ]; then /usr/bin/trash "$f" >/dev/null 2>&1 && return 0; fi',
    '    osascript -e \'on run argv\' -e \'tell application "Finder" to delete (POSIX file (item 1 of argv) as alias)\' -e \'end run\' "$f" >/dev/null 2>&1 && return 0',
    '  else',
    '    if command -v gio >/dev/null 2>&1; then gio trash "$f" 2>/dev/null && return 0; fi',
    '    if command -v trash-put >/dev/null 2>&1; then trash-put "$f" 2>/dev/null && return 0; fi',
    '    if command -v kioclient5 >/dev/null 2>&1; then kioclient5 move "$f" trash:/ >/dev/null 2>&1 && return 0; fi',
    '  fi',
    '  mkdir -p "$FALLBACK_DIR$(dirname "$f")" && mv "$f" "$FALLBACK_DIR$f" && FALLBACK_USED=1 && return 0',
    '  return 1',
    '}',
    '',
    'echo',
    'echo "' + S.count + ': ${#DELETE[@]}"',
    'read -r -p "' + S.prompt + ': " answer',
    'if [ "$answer" != "' + S.yes + '" ]; then echo "' + S.cancelled + '"; exit 0; fi',
    '',
    'ok=0; skipped=0',
    'for i in "${!DELETE[@]}"; do',
    '  d="${DELETE[$i]}"; k="${KEEP[$i]}"; s="${SIZE[$i]}"',
    '  if [ ! -f "$d" ]; then echo "' + S.missing + ': $d" >&2; skipped=$((skipped+1)); continue; fi',
    '  if [ ! -f "$k" ]; then echo "' + S.keepMissing + ': $d" >&2; skipped=$((skipped+1)); continue; fi',
    '  if [ "$(fsize "$d")" != "$s" ] || [ "$(fsize "$k")" != "$s" ]; then echo "' + S.sizeChanged + ': $d" >&2; skipped=$((skipped+1)); continue; fi',
    '  if [ "$CHECK_CONTENT" = 1 ] && ! cmp -s "$d" "$k"; then echo "' + S.contentDiff + ': $d" >&2; skipped=$((skipped+1)); continue; fi',
    '  if to_trash "$d"; then echo "' + S.trashed + ': $d"; ok=$((ok+1)); else echo "' + S.error + ': $d" >&2; skipped=$((skipped+1)); fi',
    'done',
    'echo',
    'echo "' + S.summary1 + ': $ok, ' + S.summary2 + ': $skipped"',
    'if [ -n "$FALLBACK_USED" ]; then echo "' + S.fallback + ': $FALLBACK_DIR"; fi',
  ];
  return lines.join('\n') + '\n';   // no BOM: it would break the shebang line
}

$('dlScript').addEventListener('click', () => {
  const sel = selection();
  const text = IS_WIN ? buildPowerShell(sel) : buildBash(sel);
  const blob = new Blob([text], {type: 'text/plain;charset=utf-8'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = t('scriptName') + SCRIPT_EXT;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
});

// ------------------------------------------------------------------ read errors
function renderErrors() {
  if (!M.errorCount) return;
  $('errorsBox').innerHTML = `<details class="errors"><summary>${t('errors')(M.errorCount)}</summary><ul>` +
    M.errors.map(([p, e]) => `<li><span class="mono">${esc(p)}</span> — ${esc(e)}</li>`).join('') +
    (M.errorCount > M.errors.length ? `<li>${t('more')(M.errorCount - M.errors.length)}</li>` : '') + '</ul></details>';
}

// ------------------------------------------------------------------ language switch
function renderAll() { renderHeader(); renderToolbar(); applyFilter(); updateBottom(); renderErrors(); }
document.querySelectorAll('.langs button').forEach(b => b.addEventListener('click', () => {
  L = b.dataset.lang;
  try { localStorage.setItem('duplicates-lang', L); } catch (e) {}
  renderAll();
}));

let searchTimer;
$('search').addEventListener('input', () => { clearTimeout(searchTimer); searchTimer = setTimeout(applyFilter, 200); });
['fType', 'fExt', 'fMarked', 'sort'].forEach(id => $(id).addEventListener('change', applyFilter));
renderAll();
})();
</script>
</body>
</html>
"""


if __name__ == "__main__":
    main()
