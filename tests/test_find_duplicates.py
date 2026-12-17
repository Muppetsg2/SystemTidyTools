"""End-to-end tests for find_duplicates.py on a small folder tree."""

import json
import os
import re

import find_duplicates as fd
import pytest

BIG = os.urandom(300 * 1024)  # larger than 2 x CHUNK, so all four stages are used


def write(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)


@pytest.fixture
def tree(tmp_path):
    root = tmp_path / "data"
    write(root / "A" / "movie.bin", BIG)
    write(root / "B" / "copy of movie.bin", BIG)
    write(root / "A" / "AA" / "movie.bin", BIG)
    fake = bytearray(BIG)
    fake[len(fake) // 2] ^= 0xFF  # same size, start and end: only stage 3 can tell
    write(root / "B" / "fake.bin", bytes(fake))
    write(root / "A" / "note.txt", b"hello" * 100)
    write(root / "A" / "note (1).txt", b"hello" * 100)
    write(root / "C" / "other.txt", b"world" * 100)  # same size, different content
    write(root / "C" / "empty1.txt", b"")
    write(root / "C" / "empty2.txt", b"")
    return root


def scan(root, tmp_path, *args):
    report = tmp_path / "report.html"
    opts = fd.build_parser().parse_args([str(root), "--no-open", "--report", str(report), "--threads", "2", *args])
    assert fd.run(opts) == 0
    html = report.read_text(encoding="utf-8")
    payload = re.search(r'<script type="application/json" id="data">(.*?)</script>', html, re.S).group(1)
    data = json.loads(payload.replace("<\\/", "</"))
    groups = sorted(sorted(os.path.relpath(f["s"], root) for f in g["files"]) for g in data["groups"])
    return data, groups


def test_tree_mode_finds_duplicates_across_folders(tree, tmp_path):
    data, groups = scan(tree, tmp_path)
    sep = os.sep
    assert groups == [
        [f"A{sep}AA{sep}movie.bin", f"A{sep}movie.bin", f"B{sep}copy of movie.bin"],
        [f"A{sep}note (1).txt", f"A{sep}note.txt"],
    ]
    stages = [s["files"] for s in data["meta"]["stages"]]
    assert stages == [7, 6, 5, 5]  # size -> quick checksum -> full checksum -> byte-by-byte


def test_folder_mode_only_compares_files_in_the_same_folder(tree, tmp_path):
    _, groups = scan(tree, tmp_path, "--mode", "folder")
    assert groups == [[f"A{os.sep}note (1).txt", f"A{os.sep}note.txt"]]


def test_empty_files_are_included_with_min_size_zero(tree, tmp_path):
    _, groups = scan(tree, tmp_path, "--min-size", "0", "--no-byte-compare")
    assert [f"C{os.sep}empty1.txt", f"C{os.sep}empty2.txt"] in groups


def test_report_metadata(tree, tmp_path, monkeypatch):
    monkeypatch.setattr(fd, "LANG", fd.LANG)  # restore the language after the test
    data, _ = scan(tree, tmp_path, "--lang", "pl")
    meta = data["meta"]
    assert meta["lang"] == "pl"
    assert meta["platform"] in ("windows", "linux", "macos")
    assert meta["files"] == 7  # empty files are skipped by default


@pytest.mark.parametrize(("n", "expected"), [(1, "1 plik"), (3, "3 pliki"), (5, "5 plików"), (22, "22 pliki")])
def test_polish_plurals(monkeypatch, n, expected):
    monkeypatch.setattr(fd, "LANG", "pl")
    assert fd.plural(n, "file") == expected
