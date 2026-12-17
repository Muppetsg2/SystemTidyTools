"""Tests for path_cleanup.py. The Windows logic is pure string handling, so it is tested on every OS."""

import shutil
import subprocess

import path_cleanup as pc
import pytest

ENV = {
    "SYSTEMROOT": r"C:\Windows",
    "PROGRAMFILES": r"C:\Program Files",
    "JAVA_HOME": r"C:\Program Files\Java\jdk-21",
}


def exists(path):
    """Fake isdir: only folders without 'missing' in their name exist."""
    return "missing" not in path.lower()


def kept(entries):
    return [e.value for e in entries if e.keep]


# --------------------------------------------------------------------------- Windows


def test_split_respects_quotes():
    assert pc.split_windows_path(r'C:\a;"C:\b;c";C:\d') == [r"C:\a", r'"C:\b;c"', r"C:\d"]


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        (r"  C:\Tools\bin\  ", r"C:\Tools\bin"),
        (r"C:\\Tools\\\bin", r"C:\Tools\bin"),
        (r"\\server\share\tools\\", r"\\server\share\tools"),  # UNC prefix must survive
        ("C:\\", "C:\\"),  # drive root keeps its backslash
        (r'"C:\Program Files\App"', r"C:\Program Files\App"),
        ("C:\\Tools\r\n", r"C:\Tools"),
    ],
)
def test_clean_windows_entry(raw, expected):
    assert pc.clean_windows_entry(raw) == expected


def test_duplicates_are_case_insensitive_and_expanded():
    raw = r"C:\Windows\System32;c:\windows\system32\;%SystemRoot%\System32;C:\Tools"
    entries, _ = pc.analyse_windows(raw, ENV, isdir=exists)
    assert kept(entries) == [r"C:\Windows\System32", r"C:\Tools"]
    assert entries[1].flags == ["cleaned", "duplicate"] and entries[1].note == "1"
    assert entries[2].flags == ["duplicate"]


def test_empty_missing_and_unresolved_entries():
    raw = r"C:\Tools;;C:\Missing\bin;%NOT_DEFINED%\bin"
    entries, _ = pc.analyse_windows(raw, ENV, isdir=exists)
    assert kept(entries) == [r"C:\Tools", r"C:\Missing\bin", r"%NOT_DEFINED%\bin"]
    assert entries[1].flags == ["empty"]
    assert entries[2].flags == ["missing"]
    assert entries[3].flags == ["unresolved"]

    entries, _ = pc.analyse_windows(raw, ENV, remove_missing=True, isdir=exists)
    assert kept(entries) == [r"C:\Tools", r"%NOT_DEFINED%\bin"]


def test_user_entries_already_in_system_path():
    _, system_keys = pc.analyse_windows(r"C:\Windows;C:\Tools", ENV, isdir=exists)
    entries, _ = pc.analyse_windows(r"C:\TOOLS\;C:\Users\me\bin", ENV, earlier_keys=system_keys, isdir=exists)
    assert kept(entries) == [r"C:\Users\me\bin"]
    assert "in_system" in entries[0].flags


def test_shorten_uses_longest_variable_at_path_boundary():
    candidates = pc.shorten_candidates(
        {
            "SystemRoot": r"C:\Windows",
            "ProgramFiles": r"C:\Program Files",
            "JAVA_HOME": r"C:\Program Files\Java\jdk-21\\",
            "PY": r"C:\Python3",
            "TEMP": r"C:\Temp",  # excluded: temporary folder
            "NESTED": r"%SystemRoot%\Tools",  # excluded: refers to another variable
            "DRIVE": "D:\\",  # excluded: too short, would match everything
        }
    )
    names = [n for n, _ in candidates]
    assert names[0] == "JAVA_HOME"  # longest value first
    assert not {"TEMP", "NESTED", "DRIVE"} & set(names)

    assert pc.shorten_entry(r"C:\WINDOWS\system32", candidates) == r"%SystemRoot%\system32"
    assert pc.shorten_entry(r"C:\Program Files\Java\jdk-21\bin", candidates) == r"%JAVA_HOME%\bin"
    assert pc.shorten_entry(r"C:\Python3\Scripts", candidates) == r"%PY%\Scripts"
    assert pc.shorten_entry(r"C:\Python311\Scripts", candidates) == r"C:\Python311\Scripts"  # not a boundary
    assert pc.shorten_entry(r"C:\Windows", candidates) == "%SystemRoot%"
    assert pc.shorten_entry(r"%ProgramFiles%\Git", candidates) == r"%ProgramFiles%\Git"


def test_shortened_entries_are_still_deduplicated():
    candidates = pc.shorten_candidates({"SystemRoot": r"C:\Windows"})
    entries, _ = pc.analyse_windows(r"%SystemRoot%\system32;C:\Windows\System32", ENV, candidates, isdir=exists)
    assert kept(entries) == [r"%SystemRoot%\system32"]


# --------------------------------------------------------------------------- Linux / macOS


def test_analyse_unix():
    raw = "/usr/local/bin:/usr/bin::/usr/bin/:/opt/missing:~/bin:node_modules/.bin:/usr//local/bin"
    entries = pc.analyse_unix(raw, isdir=exists)
    assert kept(entries) == ["/usr/local/bin", "/usr/bin", "/opt/missing", "~/bin", "node_modules/.bin"]
    flags = {e.original: e.flags for e in entries}
    assert flags[""] == ["empty"]
    assert flags["/usr/bin/"] == ["cleaned", "duplicate"]
    assert flags["/opt/missing"] == ["missing"]
    assert flags["~/bin"] == ["tilde"]
    assert flags["node_modules/.bin"] == ["relative"]

    entries = pc.analyse_unix(raw, remove_missing=True, isdir=exists)
    assert "/opt/missing" not in kept(entries)


def test_install_block_is_idempotent():
    snippet = pc.rc_snippet("bash")
    once = pc.install_block("export EDITOR=vim\n", snippet)
    twice = pc.install_block(once, pc.rc_snippet("bash", remove_missing=True))
    assert once.startswith("export EDITOR=vim\n")
    assert twice.count(pc.BLOCK_START) == 1
    assert "[ -d " in twice  # the block was replaced, not appended


@pytest.mark.skipif(not shutil.which("bash"), reason="bash is not installed")
def test_bash_snippet_removes_duplicates(tmp_path):
    (tmp_path / "a").mkdir()
    (tmp_path / "b").mkdir()
    a, b, gone = tmp_path / "a", tmp_path / "b", tmp_path / "gone"
    start = f"{a}:{b}::{a}:{gone}:{b}"

    def run(snippet):
        script = f'PATH="{start}"\n{snippet}\nprintf %s "$PATH"'
        return subprocess.run(["bash", "-c", script], capture_output=True, text=True, check=True).stdout

    assert run(pc.rc_snippet("bash")) == f"{a}:{b}:{gone}"
    assert run(pc.rc_snippet("bash", remove_missing=True)) == f"{a}:{b}"


@pytest.mark.skipif(not shutil.which("zsh"), reason="zsh is not installed")
def test_zsh_snippet_removes_duplicates(tmp_path):
    (tmp_path / "a").mkdir()
    a, gone = tmp_path / "a", tmp_path / "gone"
    script = f'PATH="{a}::{a}:{gone}"\n{pc.rc_snippet("zsh", remove_missing=True)}\nprint -rn -- "$PATH"'
    out = subprocess.run(["zsh", "-fc", script], capture_output=True, text=True, check=True).stdout
    assert out == str(a)


def test_windows_workflow_with_fake_registry(monkeypatch, capsys):
    registry = {
        "system": {
            "Path": (r"C:\Windows\system32;C:\Windows;C:\Windows\System32\;;C:\Tools", 2),
            "JAVA_HOME": ("x", 1),
        },
        "user": {"Path": (r"C:\Tools;C:\Users\me\bin", 2)},
    }
    monkeypatch.setattr(pc, "read_registry_env", lambda scope: registry[scope])
    monkeypatch.setenv("SystemRoot", r"C:\Windows")
    monkeypatch.setattr(pc, "LANG", "en")
    opts = pc.parse_options(["--shorten"], windows=True)
    assert pc.run_windows(opts) == 0
    out = capsys.readouterr().out
    assert r"%SystemRoot%\system32;%SystemRoot%;C:\Tools" in out  # cleaned system PATH
    assert "already in the system PATH" in out
    assert "Nothing was changed" in out


def test_scope_system_does_not_read_user_path(monkeypatch, capsys):
    read = []

    def fake_registry(scope):
        read.append(scope)
        return {"Path": (r"C:\Windows;C:\Windows", 2)}

    monkeypatch.setattr(pc, "read_registry_env", fake_registry)
    monkeypatch.setattr(pc, "LANG", "en")
    assert pc.run_windows(pc.parse_options(["--scope", "system"], windows=True)) == 0
    out = capsys.readouterr().out
    assert read == ["system"]
    assert "User PATH" not in out


@pytest.mark.parametrize("args", [["--copy"], ["--copy", "--scope", "both"]])
def test_windows_copy_without_single_scope_is_an_error(args, capsys):
    with pytest.raises(SystemExit) as exc:
        pc.parse_options(args, windows=True)
    assert exc.value.code == 2
    assert "--scope system" in capsys.readouterr().err


def test_windows_copy_with_single_scope_is_accepted():
    opts = pc.parse_options(["--copy", "--scope", "user"], windows=True)
    assert opts.copy and opts.scope == "user"


@pytest.mark.parametrize("args", [["--scope", "system"], ["--shorten"]])
def test_windows_only_options_are_rejected_elsewhere(args, capsys):
    with pytest.raises(SystemExit) as exc:
        pc.parse_options(args, windows=False)
    assert exc.value.code == 2
    assert f"unrecognized arguments: {args[0]}" in capsys.readouterr().err


def test_copy_needs_no_scope_outside_windows():
    assert pc.parse_options(["--copy"], windows=False).copy  # no scope needed outside Windows
