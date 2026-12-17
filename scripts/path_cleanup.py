#!/usr/bin/env python3
"""
path_cleanup.py - inspect and tidy up the PATH variable (Windows, Linux, macOS)

Windows
  Reads the system PATH (HKEY_LOCAL_MACHINE) and the user PATH (HKEY_CURRENT_USER)
  straight from the registry and:
    - removes empty entries, stray quotes, whitespace and doubled backslashes,
    - removes duplicates (case-insensitive, C:\\Windows and %SystemRoot% count as the same),
    - removes user entries that are already in the system PATH,
    - flags folders that do not exist (removed only with --remove-missing),
    - optionally shortens entries to variables (--shorten), e.g. C:\\Windows -> %SystemRoot%.
  Nothing is written without --apply. With --apply the old values are exported to .reg
  files first (double-click such a file to restore it).

Linux / macOS
  Analyses the current $PATH: duplicates, empty, relative and missing entries.
  Lists the startup files that modify PATH and prints a cleaned `export PATH=...` line.
  With --apply it adds a small block to your shell startup file (after making a backup)
  that removes duplicate entries every time a shell starts.

Usage:
  python path_cleanup.py                         (analysis only, nothing is changed)
  python path_cleanup.py --shorten               (Windows: also use %VARIABLES%)
  python path_cleanup.py --scope user --apply
  python path_cleanup.py --remove-missing --apply
  python path_cleanup.py --help                  (all options)

No third-party packages are required.
"""

import argparse
import datetime as dt
import locale
import ntpath
import os
import posixpath
import re
import shutil
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Dict, List, Optional, Set, Tuple

VERSION = "2.0"
IS_WINDOWS = os.name == "nt"
WIN_SYSTEM_KEY = r"SYSTEM\CurrentControlSet\Control\Session Manager\Environment"
WIN_USER_KEY = "Environment"
WIN_LONG_PATH = 2047  # setx and some installers truncate longer values

# Variables Windows defines itself (not stored next to PATH in the registry)
WIN_BUILTIN_SYSTEM = (
    "SystemRoot", "SystemDrive", "windir", "ProgramFiles", "ProgramFiles(x86)", "ProgramW6432",
    "ProgramData", "CommonProgramFiles", "CommonProgramFiles(x86)", "CommonProgramW6432",
    "ALLUSERSPROFILE", "PUBLIC",
)  # fmt: skip
WIN_BUILTIN_USER = ("USERPROFILE", "LOCALAPPDATA", "APPDATA", "HOMEDRIVE", "HOMEPATH", "USERNAME")

# Never used by --shorten: not folders, temporary folders, or aliases of a preferred name
SHORTEN_EXCLUDED = {
    "TEMP", "TMP", "PATH", "PATHEXT", "PSMODULEPATH", "COMSPEC", "SYSTEMDRIVE", "HOMEDRIVE",
    "HOMEPATH", "USERNAME", "WINDIR", "ALLUSERSPROFILE", "PUBLIC", "PROGRAMW6432", "COMMONPROGRAMW6432",
    "DRIVERDATA", "OS", "PROCESSOR_ARCHITECTURE", "NUMBER_OF_PROCESSORS",
}  # fmt: skip

# Shell startup files that commonly modify PATH (Linux and macOS)
STARTUP_FILES = (
    "~/.profile", "~/.bash_profile", "~/.bash_login", "~/.bashrc", "~/.zshenv", "~/.zprofile",
    "~/.zshrc", "~/.zlogin", "~/.config/fish/config.fish", "/etc/environment", "/etc/profile",
    "/etc/profile.d/*.sh", "/etc/bash.bashrc", "/etc/bashrc", "/etc/zshenv", "/etc/zprofile",
    "/etc/zshrc", "/etc/zsh/zshenv", "/etc/zsh/zprofile", "/etc/zsh/zshrc",
)  # fmt: skip
MACOS_PATH_FILES = ("/etc/paths", "/etc/paths.d/*")  # read by macOS path_helper, one folder per line

BLOCK_START = "# >>> SystemTidyTools: path_cleanup >>>"
BLOCK_END = "# <<< SystemTidyTools: path_cleanup <<<"


# --------------------------------------------------------------------------- translations

MESSAGES = {
    "en": {
        "h_description": "Inspect and tidy up the PATH variable (Windows, Linux, macOS).",
        "h_scope": "which PATH to process: system (the user PATH is not read at all), user or both (default)",
        "h_shorten": "replace folders with variables, e.g. C:\\Windows -> %%SystemRoot%%",
        "h_remove_missing": "also remove folders that do not exist",
        "h_apply": "save the result (Windows: registry, Linux/macOS: shell startup file); a backup is made first",
        "h_yes": "do not ask for confirmation with --apply",
        "h_copy": "copy the cleaned export PATH=... line to the clipboard",
        "h_copy_win": "copy the cleaned value to the clipboard (needs --scope system or --scope user)",
        "h_rc_file": "Linux/macOS: startup file changed by --apply (default: ~/.zshrc or ~/.bashrc)",
        "h_no_color": "disable colors",
        "h_lang": "language of messages: en or pl (default: system language)",
        "scope_system": "System PATH (HKEY_LOCAL_MACHINE)",
        "scope_user": "User PATH (HKEY_CURRENT_USER)",
        "scope_unix": "Current PATH",
        "stats": "{entries}, {chars} characters",
        "f_cleaned": "cleaned up",
        "f_shortened": "shortened to a variable",
        "f_duplicate": "duplicate of #{0}",
        "f_in_system": "already in the system PATH",
        "f_empty": "empty entry",
        "f_missing": "folder does not exist",
        "f_missing_kept": "folder does not exist (kept, use --remove-missing)",
        "f_unresolved": "unknown variable",
        "f_relative": "relative path: depends on the current folder (security risk)",
        "f_tilde": "'~' is not expanded by every program, use $HOME",
        "summary": "Summary",
        "sum_line": "{name}: {before} -> {after} entries, {cb} -> {ca} characters",
        "long_warning": "{name} is longer than {0} characters: setx and some installers can truncate it.",
        "nothing": "PATH is already tidy, nothing to change.",
        "new_value": "Cleaned {name}:",
        "dry_run": "Nothing was changed. Run again with --apply to save it (a backup is made first).",
        "need_admin": "Changing the system PATH needs administrator rights: run the terminal as Administrator "
        "or use --scope user.",
        "confirm": "Save the changes to {name}? [y/N]: ",
        "yes_answers": "y,yes",
        "skipped": "Skipped: {name}",
        "backup": "Backup: {0}",
        "saved": "Saved: {name}",
        "new_terminal": "Open a new terminal (or sign out and in) to see the new PATH.",
        "copied": "The cleaned value was copied to the clipboard.",
        "copy_failed": "Could not copy to the clipboard (no clipboard tool found).",
        "copy_scope": "--copy needs a single PATH: add --scope system or --scope user",
        "registry_error": "Could not read the registry: {0}",
        "sources": "Startup files that change PATH",
        "no_sources": "No startup files that change PATH were found.",
        "export_hint": "Paste this line into a terminal to clean the PATH of the current session:",
        "permanent_hint": "To make it permanent, fix the startup files listed above or run with --apply.",
        "unknown_shell": "Unknown shell {0!r}: use --rc-file to choose the bash or zsh startup file.",
        "fish": "fish removes duplicates itself (fish_add_path); fix the entries in config.fish manually.",
        "rc_block": "The following block will be added to {0}:",
        "rc_saved": "Saved to {0}. Open a new terminal to use it.",
        "file_plural": ("entry", "entries"),
    },
    "pl": {
        "h_description": "Analiza i porządkowanie zmiennej PATH (Windows, Linux, macOS).",
        "h_scope": "który PATH przetwarzać: system (PATH użytkownika w ogóle nie jest czytany), "
        "user lub both (domyślnie)",
        "h_shorten": "zamień foldery na zmienne, np. C:\\Windows -> %%SystemRoot%%",
        "h_remove_missing": "usuń też foldery, które nie istnieją",
        "h_apply": "zapisz wynik (Windows: rejestr, Linux/macOS: plik startowy powłoki); najpierw robi kopię",
        "h_yes": "nie pytaj o potwierdzenie przy --apply",
        "h_copy": "skopiuj oczyszczoną linię export PATH=... do schowka",
        "h_copy_win": "skopiuj oczyszczoną wartość do schowka (wymaga --scope system lub --scope user)",
        "h_rc_file": "Linux/macOS: plik startowy zmieniany przez --apply (domyślnie ~/.zshrc lub ~/.bashrc)",
        "h_no_color": "wyłącz kolory",
        "h_lang": "język komunikatów: en lub pl (domyślnie: język systemu)",
        "scope_system": "Systemowy PATH (HKEY_LOCAL_MACHINE)",
        "scope_user": "PATH użytkownika (HKEY_CURRENT_USER)",
        "scope_unix": "Bieżący PATH",
        "stats": "{entries}, {chars} znaków",
        "f_cleaned": "oczyszczony",
        "f_shortened": "skrócony do zmiennej",
        "f_duplicate": "duplikat #{0}",
        "f_in_system": "jest już w systemowym PATH",
        "f_empty": "pusty wpis",
        "f_missing": "folder nie istnieje",
        "f_missing_kept": "folder nie istnieje (zostawiony, użyj --remove-missing)",
        "f_unresolved": "nieznana zmienna",
        "f_relative": "ścieżka względna: zależy od bieżącego folderu (ryzyko bezpieczeństwa)",
        "f_tilde": "'~' nie jest rozwijany przez każdy program, użyj $HOME",
        "summary": "Podsumowanie",
        "sum_line": "{name}: {before} -> {after} wpisów, {cb} -> {ca} znaków",
        "long_warning": "{name} ma ponad {0} znaków: setx i niektóre instalatory mogą go obciąć.",
        "nothing": "PATH jest uporządkowany, nie ma czego zmieniać.",
        "new_value": "Oczyszczony {name}:",
        "dry_run": "Nic nie zostało zmienione. Uruchom ponownie z --apply, aby zapisać (najpierw powstanie kopia).",
        "need_admin": "Zmiana systemowego PATH wymaga uprawnień administratora: uruchom terminal jako "
        "administrator albo użyj --scope user.",
        "confirm": "Zapisać zmiany w: {name}? [t/N]: ",
        "yes_answers": "t,tak,y,yes",
        "skipped": "Pominięto: {name}",
        "backup": "Kopia zapasowa: {0}",
        "saved": "Zapisano: {name}",
        "new_terminal": "Otwórz nowy terminal (albo wyloguj się i zaloguj), aby zobaczyć nowy PATH.",
        "copied": "Oczyszczona wartość została skopiowana do schowka.",
        "copy_failed": "Nie udało się skopiować do schowka (brak narzędzia do schowka).",
        "copy_scope": "--copy wymaga jednego PATH: dodaj --scope system albo --scope user",
        "registry_error": "Nie udało się odczytać rejestru: {0}",
        "sources": "Pliki startowe, które zmieniają PATH",
        "no_sources": "Nie znaleziono plików startowych zmieniających PATH.",
        "export_hint": "Wklej tę linię do terminala, aby oczyścić PATH bieżącej sesji:",
        "permanent_hint": "Aby zmiana była trwała, popraw wymienione wyżej pliki startowe albo uruchom z --apply.",
        "unknown_shell": "Nieznana powłoka {0!r}: wskaż plik startowy bash lub zsh opcją --rc-file.",
        "fish": "fish sam usuwa duplikaty (fish_add_path); popraw wpisy w config.fish ręcznie.",
        "rc_block": "Do pliku {0} zostanie dodany blok:",
        "rc_saved": "Zapisano w {0}. Otwórz nowy terminal, aby z niego korzystać.",
        "file_plural": ("wpis", "wpisy", "wpisów"),
    },
}

LANG = "en"


def tr(key, *args, **kwargs):
    """Return the translated message for the current language."""
    msg = MESSAGES[LANG].get(key) or MESSAGES["en"][key]
    return msg.format(*args, **kwargs) if (args or kwargs) else msg


def fmt_int(n: int) -> str:
    s = f"{n:,}"
    return s.replace(",", " ") if LANG == "pl" else s


def plural_entries(n: int) -> str:
    forms = MESSAGES[LANG]["file_plural"]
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


def detect_language() -> str:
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


# --------------------------------------------------------------------------- console output


class Colors:
    def __init__(self, enabled: bool):
        if enabled and IS_WINDOWS:
            os.system("")  # turns on ANSI escape codes in the Windows console
        codes = {"red": "31", "green": "32", "yellow": "33", "cyan": "36", "dim": "2", "bold": "1"}
        for name, code in codes.items():
            setattr(self, name, (lambda c: lambda s: f"\033[{c}m{s}\033[0m")(code) if enabled else str)


C = Colors(False)


# --------------------------------------------------------------------------- analysis (pure functions)


@dataclass
class Entry:
    original: str
    value: str
    flags: List[str] = field(default_factory=list)
    keep: bool = True
    note: str = ""  # number of the first occurrence for duplicates

    @property
    def changed(self) -> bool:
        return self.keep and self.value != self.original


def split_windows_path(value: str) -> List[str]:
    """Split a Windows PATH on ';' but not inside double quotes."""
    parts, buf, quoted = [], [], False
    for ch in value:
        if ch == '"':
            quoted = not quoted
            buf.append(ch)
        elif ch == ";" and not quoted:
            parts.append("".join(buf))
            buf = []
        else:
            buf.append(ch)
    parts.append("".join(buf))
    return parts


_CONTROL_CHARS = re.compile(r"[\x00-\x1f]")
_WIN_VAR = re.compile(r"%([^%;]+)%")
_DRIVE_ROOT = re.compile(r"[A-Za-z]:\\")


def clean_windows_entry(entry: str) -> str:
    """Remove control characters, surrounding quotes, doubled and trailing backslashes."""
    e = _CONTROL_CHARS.sub("", entry).strip()
    if len(e) >= 2 and e.startswith('"') and e.endswith('"') and ";" not in e[1:-1]:
        e = e[1:-1].strip()
    prefix = "\\\\" if e.startswith("\\\\") else ""  # keep the UNC prefix: \\server\share
    e = prefix + re.sub(r"\\{2,}", r"\\", e[len(prefix) :])
    if e.endswith("\\") and not _DRIVE_ROOT.fullmatch(e) and e != "\\\\":
        e = e.rstrip("\\")
    return e


def expand_windows(value: str, env: Dict[str, str]) -> str:
    """Expand %VARIABLES% (keys of env must be upper case); unknown variables stay as they are."""
    for _ in range(5):  # values may refer to other variables
        new = _WIN_VAR.sub(lambda m: env.get(m.group(1).upper(), m.group(0)), value)
        if new == value:
            break
        value = new
    return value


def windows_key(value: str, env: Dict[str, str]) -> str:
    """Comparison key: expanded, normalised and case-insensitive."""
    return ntpath.normcase(ntpath.normpath(expand_windows(value, env)))


def shorten_candidates(variables: Dict[str, str]) -> List[Tuple[str, str]]:
    """Variables usable by --shorten, longest value first.
    Only plain absolute folder paths are used: values with %references% are skipped,
    because Windows does not reliably expand nested variables inside PATH."""
    out = []
    for name, value in variables.items():
        if name.upper() in SHORTEN_EXCLUDED or "%" in value or ";" in value:
            continue
        value = value.strip()
        if not re.match(r"^([A-Za-z]:\\|\\\\[^\\]+\\[^\\]+)", value):
            continue
        if not _DRIVE_ROOT.fullmatch(value):
            value = value.rstrip("\\")
        if len(value) < 4:  # a bare drive such as C:\ would match almost everything
            continue
        out.append((name, value))
    out.sort(key=lambda nv: (-len(nv[1]), nv[0].lower()))
    return out


def shorten_entry(value: str, candidates: List[Tuple[str, str]]) -> str:
    """Replace the longest matching folder prefix with %NAME% (only at a path boundary)."""
    if value.startswith("%"):
        return value
    low = value.lower()
    for name, folder in candidates:
        prefix = folder.lower()
        if low == prefix or low.startswith(prefix + "\\"):
            return f"%{name}%" + value[len(folder) :]
    return value


def analyse_windows(
    raw: str,
    env: Dict[str, str],
    candidates: Optional[List[Tuple[str, str]]] = None,
    earlier_keys: Optional[Set[str]] = None,
    remove_missing: bool = False,
    isdir: Callable[[str], bool] = os.path.isdir,
) -> Tuple[List[Entry], Set[str]]:
    """Analyse one Windows PATH value. Returns the entries and the keys of the kept ones."""
    entries: List[Entry] = []
    seen: Dict[str, int] = {}
    for number, original in enumerate(split_windows_path(raw), 1):
        e = Entry(original, clean_windows_entry(original))
        entries.append(e)
        if not e.value:
            e.flags.append("empty")
            e.keep = False
            continue
        if e.value != original:
            e.flags.append("cleaned")
        if candidates:
            short = shorten_entry(e.value, candidates)
            if short != e.value:
                e.value = short
                e.flags.append("shortened")
        expanded = expand_windows(e.value, env)
        key = windows_key(e.value, env)
        if earlier_keys and key in earlier_keys:
            e.flags.append("in_system")
            e.keep = False
        elif key in seen:
            e.flags.append("duplicate")
            e.note = str(seen[key])
            e.keep = False
        else:
            seen[key] = number
            if _WIN_VAR.search(expanded):
                e.flags.append("unresolved")
            elif not isdir(expanded):
                e.flags.append("missing")
                e.keep = not remove_missing
    return entries, set(seen)


def analyse_unix(
    raw: str,
    remove_missing: bool = False,
    isdir: Callable[[str], bool] = os.path.isdir,
) -> List[Entry]:
    """Analyse a Linux/macOS PATH value."""
    entries: List[Entry] = []
    seen: Dict[str, int] = {}
    for number, original in enumerate(raw.split(":"), 1):
        e = Entry(original, original.strip())
        entries.append(e)
        if not e.value:
            e.flags.append("empty")  # an empty entry means the current folder
            e.keep = False
            continue
        if e.value.startswith("/"):
            e.value = posixpath.normpath(e.value)
            if e.value.startswith("//"):  # normpath keeps a leading '//'
                e.value = "/" + e.value.lstrip("/")
        if e.value != original:
            e.flags.append("cleaned")
        if e.value in seen:
            e.flags.append("duplicate")
            e.note = str(seen[e.value])
            e.keep = False
            continue
        seen[e.value] = number
        if e.value.startswith("~"):
            e.flags.append("tilde")
        elif not e.value.startswith("/"):
            e.flags.append("relative")
        elif not isdir(e.value):
            e.flags.append("missing")
            e.keep = not remove_missing
    return entries


def count_entries(raw: str, entries: List[Entry]) -> int:
    """Number of entries in the original value (an empty PATH has none)."""
    return len(entries) if raw else 0


def join_entries(entries: List[Entry], sep: str) -> str:
    return sep.join(e.value for e in entries if e.keep)


def rc_snippet(shell: str, remove_missing: bool = False) -> str:
    """Shell code that removes duplicate (and optionally missing) PATH entries at startup."""
    if shell == "zsh":
        body = [
            "typeset -U path PATH  # keep only the first occurrence of every folder",
            "path=(${path:#})      # drop empty entries",
        ]
        if remove_missing:
            body.append("path=(${^path}(N-/))  # drop folders that do not exist")
    else:
        body = [
            '__stt_new=""',
            'IFS=: read -r -a __stt_parts <<< "$PATH"',
            'for __stt_dir in "${__stt_parts[@]}"; do',
            '  [ -n "$__stt_dir" ] || continue',
        ]
        if remove_missing:
            body.append('  [ -d "$__stt_dir" ] || continue')
        body += [
            '  case ":$__stt_new:" in *":$__stt_dir:"*) ;; *) __stt_new="${__stt_new:+$__stt_new:}$__stt_dir" ;; esac',
            "done",
            'export PATH="$__stt_new"',
            "unset __stt_new __stt_parts __stt_dir",
        ]
    header = "# Removes duplicate PATH entries (added by path_cleanup.py --apply; delete this block to undo)"
    return "\n".join([BLOCK_START, header, *body, BLOCK_END]) + "\n"


def install_block(text: str, snippet: str) -> str:
    """Insert the snippet into a startup file's text, replacing an earlier block."""
    pattern = re.compile(re.escape(BLOCK_START) + r".*?" + re.escape(BLOCK_END) + r"\n?", re.S)
    if pattern.search(text):
        return pattern.sub(lambda _: snippet, text, count=1)
    if text and not text.endswith("\n"):
        text += "\n"
    return text + ("\n" if text else "") + snippet


# --------------------------------------------------------------------------- Windows: registry


def _winreg_location(scope: str):
    import winreg

    if scope == "system":
        return winreg.HKEY_LOCAL_MACHINE, WIN_SYSTEM_KEY, "HKEY_LOCAL_MACHINE\\" + WIN_SYSTEM_KEY
    return winreg.HKEY_CURRENT_USER, WIN_USER_KEY, "HKEY_CURRENT_USER\\" + WIN_USER_KEY


def read_registry_env(scope: str) -> Dict[str, Tuple[str, int]]:
    """All string values of the Environment key: {name: (raw value, registry type)}."""
    import winreg

    root, sub, _ = _winreg_location(scope)
    out = {}
    try:
        with winreg.OpenKey(root, sub) as key:
            i = 0
            while True:
                try:
                    name, value, kind = winreg.EnumValue(key, i)
                except OSError:
                    break
                if kind in (winreg.REG_SZ, winreg.REG_EXPAND_SZ):
                    out[name] = (str(value), kind)
                i += 1
    except FileNotFoundError:
        pass
    return out


def find_path_name(values: Dict[str, Tuple[str, int]]) -> Optional[str]:
    return next((n for n in values if n.upper() == "PATH"), None)


def backup_registry(scope: str) -> str:
    _, _, full = _winreg_location(scope)
    name = f"path_backup_{scope}_{dt.datetime.now():%Y%m%d_%H%M%S}.reg"
    target = os.path.abspath(name)
    subprocess.run(["reg", "export", full, target, "/y"], check=True, capture_output=True)
    return target


def write_registry_path(scope: str, name: str, value: str, kind: int) -> None:
    import winreg

    root, sub, _ = _winreg_location(scope)
    if "%" in value:
        kind = winreg.REG_EXPAND_SZ  # needed for %VARIABLES% to be expanded
    with winreg.OpenKey(root, sub, 0, winreg.KEY_SET_VALUE) as key:
        winreg.SetValueEx(key, name, 0, kind, value)


def broadcast_environment_change() -> None:
    """Tell running programs (Explorer etc.) that environment variables have changed."""
    import ctypes

    result = ctypes.c_size_t()
    ctypes.windll.user32.SendMessageTimeoutW(0xFFFF, 0x001A, 0, "Environment", 0x0002, 5000, ctypes.byref(result))


def is_admin() -> bool:
    try:
        import ctypes

        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


# --------------------------------------------------------------------------- shared helpers


def copy_to_clipboard(text: str) -> bool:
    """Copy text with the clipboard tool built into the OS (no third-party packages):
    clip on Windows, pbcopy on macOS, wl-copy / xclip / xsel on Linux."""
    commands = []
    if IS_WINDOWS:
        commands.append((["clip"], ("\ufeff" + text).encode("utf-16-le")))  # BOM keeps non-ASCII intact
    elif sys.platform == "darwin":
        commands.append((["pbcopy"], text.encode("utf-8")))
    else:
        for cmd in (["wl-copy"], ["xclip", "-selection", "clipboard"], ["xsel", "--clipboard", "--input"]):
            commands.append((cmd, text.encode("utf-8")))
    for cmd, data in commands:
        if shutil.which(cmd[0]):
            try:
                subprocess.run(cmd, input=data, check=True, timeout=10)
                return True
            except (OSError, subprocess.SubprocessError):
                continue
    return False


def confirm(question: str, assume_yes: bool) -> bool:
    if assume_yes:
        return True
    try:
        answer = input(question).strip().lower()
    except EOFError:
        return False
    return answer in tr("yes_answers").split(",")


def flag_text(e: Entry, remove_missing: bool) -> str:
    texts = []
    for f in e.flags:
        if f == "duplicate":
            texts.append(tr("f_duplicate", e.note))
        elif f == "missing":
            texts.append(tr("f_missing") if remove_missing else tr("f_missing_kept"))
        else:
            texts.append(tr("f_" + f))
    return ", ".join(texts)


def print_entries(title: str, raw: str, entries: List[Entry], remove_missing: bool) -> None:
    count = count_entries(raw, entries)
    print()
    print(C.bold(f"== {title} =="))
    print(C.dim("   " + tr("stats", entries=plural_entries(count), chars=fmt_int(len(raw)))))
    width = len(str(len(entries)))
    for number, e in enumerate(entries, 1):
        shown = e.original if e.original.strip() else "''"
        if not e.keep:
            line = C.red(f"  - {number:>{width}}  {shown}")
        elif e.changed:
            line = C.green(f"  ~ {number:>{width}}  {shown}  ->  {e.value}")
        elif e.flags:
            line = C.yellow(f"  ! {number:>{width}}  {shown}")
        else:
            line = f"    {number:>{width}}  {shown}"
        print(line)
        if e.flags:
            print(C.dim(f"      {' ' * width}  [{flag_text(e, remove_missing)}]"))


# --------------------------------------------------------------------------- Windows workflow


def run_windows(opts) -> int:
    try:
        sys_values = read_registry_env("system")
        # With --scope system the user PATH (HKEY_CURRENT_USER) is not read at all
        user_values = read_registry_env("user") if opts.scope != "system" else {}
    except OSError as exc:
        print(tr("registry_error", exc))
        return 1

    builtin_sys = {n: os.environ[n] for n in WIN_BUILTIN_SYSTEM if os.environ.get(n)}
    builtin_user = {n: os.environ[n] for n in WIN_BUILTIN_USER if os.environ.get(n)}
    sys_vars = {n: v for n, (v, _) in sys_values.items() if n.upper() != "PATH"}
    user_vars = {n: v for n, (v, _) in user_values.items() if n.upper() != "PATH"}

    # Variables visible while expanding: user PATH also sees the system variables
    env_sys = {k.upper(): v for k, v in {**builtin_sys, **sys_vars}.items()}
    env_user = {**env_sys, **{k.upper(): v for k, v in {**builtin_user, **user_vars}.items()}}
    cand_sys = shorten_candidates({**builtin_sys, **sys_vars}) if opts.shorten else None
    cand_user = shorten_candidates({**builtin_sys, **sys_vars, **builtin_user, **user_vars}) if opts.shorten else None

    sys_name = find_path_name(sys_values) or "Path"
    user_name = find_path_name(user_values) or "Path"
    sys_raw, sys_kind = sys_values.get(sys_name, ("", 2))
    user_raw, user_kind = user_values.get(user_name, ("", 2))

    sys_entries, sys_keys = analyse_windows(sys_raw, env_sys, cand_sys, None, opts.remove_missing)
    user_entries: List[Entry] = []
    if opts.scope != "system":
        user_entries, _ = analyse_windows(user_raw, env_user, cand_user, sys_keys, opts.remove_missing)

    scopes = []  # (scope, title, raw, entries, registry name, registry type)
    if opts.scope in ("system", "both"):
        scopes.append(("system", tr("scope_system"), sys_raw, sys_entries, sys_name, sys_kind))
    if opts.scope in ("user", "both"):
        scopes.append(("user", tr("scope_user"), user_raw, user_entries, user_name, user_kind))

    for _, title, raw, entries, _, _ in scopes:
        print_entries(title, raw, entries, opts.remove_missing)

    print()
    print(C.bold(tr("summary")))
    changed = []
    for scope, title, raw, entries, name, kind in scopes:
        new = join_entries(entries, ";")
        before = count_entries(raw, entries)
        after = len([e for e in entries if e.keep])
        print("  " + tr("sum_line", name=title, before=before, after=after, cb=fmt_int(len(raw)), ca=fmt_int(len(new))))
        if len(new) > WIN_LONG_PATH:
            print(C.yellow("  " + tr("long_warning", WIN_LONG_PATH, name=title)))
        if new != raw:
            changed.append((scope, title, new, name, kind))

    if opts.copy and len(scopes) == 1:  # parse_options() guarantees a single scope
        value = join_entries(scopes[0][3], ";")
        print(tr("copied") if copy_to_clipboard(value) else C.yellow(tr("copy_failed")))

    if not changed:
        print("\n" + C.green(tr("nothing")))
        return 0
    for _, title, new, _, _ in changed:
        print("\n" + tr("new_value", name=title))
        print(C.cyan(new))
    if not opts.apply:
        print("\n" + tr("dry_run"))
        return 0

    saved = False
    for scope, title, new, name, kind in changed:
        print()
        if scope == "system" and not is_admin():
            print(C.red(tr("need_admin")))
            continue
        if not confirm(tr("confirm", name=title), opts.yes):
            print(tr("skipped", name=title))
            continue
        print(tr("backup", backup_registry(scope)))
        write_registry_path(scope, name, new, kind)
        print(C.green(tr("saved", name=title)))
        saved = True
    if saved:
        broadcast_environment_change()
        print(tr("new_terminal"))
    return 0


# --------------------------------------------------------------------------- Linux / macOS workflow


def find_path_sources() -> List[str]:
    """Lines of shell startup files that change PATH (plus macOS /etc/paths entries)."""
    import glob

    found = []
    patterns = STARTUP_FILES + (MACOS_PATH_FILES if sys.platform == "darwin" else ())
    for pattern in patterns:
        for name in sorted(glob.glob(os.path.expanduser(pattern))):
            if not os.path.isfile(name):
                continue
            whole_file = name == "/etc/paths" or name.startswith("/etc/paths.d/")
            try:
                with open(name, encoding="utf-8", errors="replace") as fh:
                    in_block = False
                    for number, line in enumerate(fh, 1):
                        text = line.strip()
                        if text == BLOCK_START:
                            in_block = True
                        if in_block:
                            in_block = text != BLOCK_END
                            continue
                        if not text or text.startswith("#"):
                            continue
                        if whole_file or re.search(r"\bPATH\b|\bpath=|fish_add_path", text):
                            found.append(f"{name}:{number}: {text[:120]}")
            except OSError:
                continue
    return found


def detect_shell() -> str:
    return os.path.basename(os.environ.get("SHELL", ""))


def default_rc_file(shell: str) -> Optional[Path]:
    home = Path.home()
    if shell == "zsh":
        return Path(os.environ.get("ZDOTDIR", home)) / ".zshrc"
    if shell == "bash":
        return home / (".bash_profile" if sys.platform == "darwin" else ".bashrc")
    return None


def shell_quote(value: str) -> str:
    return "'" + value.replace("'", "'\\''") + "'"


def run_unix(opts) -> int:
    raw = os.environ.get("PATH", "")
    entries = analyse_unix(raw, opts.remove_missing)
    print_entries(tr("scope_unix"), raw, entries, opts.remove_missing)

    print()
    print(C.bold(tr("sources")))
    sources = find_path_sources()
    for line in sources[:40]:
        print("  " + line)
    if not sources:
        print("  " + tr("no_sources"))

    new = join_entries(entries, ":")
    before = count_entries(raw, entries)
    after = len([e for e in entries if e.keep])
    print()
    print(C.bold(tr("summary")))
    print("  " + tr("sum_line", name="PATH", before=before, after=after, cb=fmt_int(len(raw)), ca=fmt_int(len(new))))

    export_line = f"export PATH={shell_quote(new)}"
    if opts.copy:
        print(tr("copied") if copy_to_clipboard(export_line) else C.yellow(tr("copy_failed")))
    if new == raw:
        print("\n" + C.green(tr("nothing")))
        if not opts.apply:
            return 0
    else:
        print("\n" + tr("export_hint"))
        print(C.cyan(export_line))
        print(tr("permanent_hint"))
    if not opts.apply:
        return 0

    shell = detect_shell()
    if shell == "fish" and not opts.rc_file:
        print("\n" + C.yellow(tr("fish")))
        return 0
    rc_file = Path(opts.rc_file).expanduser() if opts.rc_file else default_rc_file(shell)
    if rc_file is None:
        print("\n" + C.red(tr("unknown_shell", shell)))
        return 2
    rc_shell = "zsh" if "zsh" in rc_file.name else "bash"
    snippet = rc_snippet(rc_shell, opts.remove_missing)
    print("\n" + tr("rc_block", rc_file))
    print(C.cyan(snippet))
    if not confirm(tr("confirm", name=str(rc_file)), opts.yes):
        print(tr("skipped", name=str(rc_file)))
        return 0
    old = rc_file.read_text(encoding="utf-8") if rc_file.exists() else ""
    if rc_file.exists():
        backup = rc_file.with_name(f"{rc_file.name}.bak-{dt.datetime.now():%Y%m%d_%H%M%S}")
        shutil.copy2(rc_file, backup)
        print(tr("backup", backup))
    rc_file.write_text(install_block(old, snippet), encoding="utf-8")
    print(C.green(tr("rc_saved", rc_file)))
    return 0


# --------------------------------------------------------------------------- program


def build_parser(windows: bool = IS_WINDOWS) -> argparse.ArgumentParser:
    """Command line options; --scope and --shorten exist only on Windows
    (Linux and macOS have a single PATH and no %VARIABLES%)."""
    ap = argparse.ArgumentParser(description=tr("h_description"))
    if windows:
        ap.add_argument("--scope", choices=["system", "user", "both"], default="both", help=tr("h_scope"))
        ap.add_argument("--shorten", action="store_true", help=tr("h_shorten"))
    ap.add_argument("--remove-missing", action="store_true", help=tr("h_remove_missing"))
    ap.add_argument("--apply", action="store_true", help=tr("h_apply"))
    ap.add_argument("-y", "--yes", action="store_true", help=tr("h_yes"))
    ap.add_argument("--copy", action="store_true", help=tr("h_copy_win" if windows else "h_copy"))
    ap.add_argument("--rc-file", metavar="FILE", help=tr("h_rc_file"))
    ap.add_argument("--no-color", action="store_true", help=tr("h_no_color"))
    ap.add_argument("--lang", choices=["en", "pl"], help=tr("h_lang"))
    ap.add_argument("--version", action="version", version=f"%(prog)s {VERSION}")
    return ap


def parse_options(args: Optional[List[str]] = None, windows: bool = IS_WINDOWS) -> argparse.Namespace:
    """Parse and validate options; invalid combinations stop the program before anything is read."""
    parser = build_parser(windows)
    opts = parser.parse_args(args)
    if windows and opts.copy and opts.scope == "both":
        parser.error(tr("copy_scope"))  # exits with code 2
    return opts


def main() -> None:
    global LANG, C
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")

    # Pick the language first, so that --help is shown in that language too
    pre = argparse.ArgumentParser(add_help=False)
    pre.add_argument("--lang", choices=["en", "pl"])
    known, _ = pre.parse_known_args()
    LANG = known.lang or detect_language()

    opts = parse_options()
    C = Colors(sys.stdout.isatty() and not opts.no_color and "NO_COLOR" not in os.environ)
    try:
        sys.exit(run_windows(opts) if IS_WINDOWS else run_unix(opts))
    except KeyboardInterrupt:
        sys.exit(130)


if __name__ == "__main__":
    main()
