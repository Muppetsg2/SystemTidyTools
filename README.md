# SystemTidyTools

Small Python scripts that help keep Windows, Linux and macOS clean and uncluttered.
Each script is a single file that only needs Python 3.8+ (no packages to install),
and none of them changes anything until you explicitly ask it to.

| Script | What it does | Windows | Linux | macOS |
|---|---|:-:|:-:|:-:|
| [`find_duplicates.py`](scripts/find_duplicates.py) | Finds duplicate files and builds an HTML report to review and delete them | ✅ | ✅ | ✅ |
| [`path_cleanup.py`](scripts/path_cleanup.py) | Removes duplicate, empty and broken entries from `PATH` | ✅ | ✅ | ✅ |

Every script accepts `--help` and `--lang en|pl`.

## find_duplicates.py

Compares files in four stages (size → checksum of the start and end → full BLAKE2b
checksum → byte-by-byte), so only real candidates are read in full.

```sh
python scripts/find_duplicates.py "D:\Photos"              # duplicates anywhere in the folder tree
python scripts/find_duplicates.py ~/Photos --mode folder   # only files lying in the same folder
python scripts/find_duplicates.py "D:\Data" --threads 2    # HDD: fewer threads are faster
```

The report shows every group of duplicates as a card with previews, filters and sorting.
Mark the copies you don't need and download a deletion script for your system
(PowerShell on Windows, bash on Linux and macOS). The script moves the files to the
Recycle Bin / Trash and first checks that the kept copy still exists with identical content.

## path_cleanup.py

```sh
python scripts/path_cleanup.py                           # analysis only, nothing is changed
python scripts/path_cleanup.py --shorten                 # Windows: use %SystemRoot%, %ProgramFiles%, ...
python scripts/path_cleanup.py --scope system --copy     # Windows: system PATH only, result to the clipboard
python scripts/path_cleanup.py --remove-missing --apply  # save the result (backup first)
```

- **Windows** – works on the system and the user `PATH` in the registry: duplicates
  (case-insensitive, also `C:\Windows` vs `%SystemRoot%`), user entries already in the
  system `PATH`, empty entries, quotes, doubled backslashes and missing folders.
  `--apply` exports the old values to `.reg` files first (double-click one to restore it).
  `--scope system` skips the user `PATH` entirely, `--scope user` changes only the user one.
  Changing the system `PATH` needs a terminal run as Administrator.
- **Linux / macOS** – analyses `$PATH`, lists the startup files that modify it and prints
  a cleaned `export PATH=...` line. `--apply` adds a small block to `~/.bashrc` or
  `~/.zshrc` (backup first) that removes duplicates every time a shell starts.

`--copy` puts the result on the clipboard with the tool built into the system
(`clip` on Windows, `pbcopy` on macOS, `wl-copy`, `xclip` or `xsel` on Linux).
On Windows it needs `--scope system` or `--scope user`. `--scope` and `--shorten` exist only on Windows.

`path_cleanup.py` replaces `pathCleanup.py` and `pathShortener.py` from the former
*WindowsPathCleanupHelpers* repository (`--shorten` does what `pathShortener.py` did).

## Development

```sh
pip install -r requirements-dev.txt
pre-commit install            # format, lint and test on every commit
pre-commit run --all-files    # run all checks by hand
pytest                        # tests only
```

Code style is kept by [Ruff](https://docs.astral.sh/ruff/) (formatter and basic lint),
configured in `pyproject.toml`.

### Adding a script

- One self-contained file in `scripts/`: standard library only, Python 3.8+.
- Read-only by default: changes happen only behind an explicit flag (`--apply`) or in a
  generated script the user runs, always with a backup or the Trash as a safety net.
- `--help` and `--lang en|pl`; code and comments in English.
- Add a row to the table above and tests to `tests/`.

## License

This project is released under the [MIT License](LICENSE).

In short:

- **You can** use, copy, modify, merge, publish, distribute, sublicense and sell the scripts,
  also in commercial and closed-source projects.
- **You must** keep the copyright notice and the license text in all copies or substantial
  portions.
- **No warranty:** the software is provided "as is".
- **No liability:** the authors are not responsible for any damage it may cause
  (for example deleted files or a changed `PATH`).

This summary is for convenience only; the full [LICENSE](LICENSE) text is what applies.
