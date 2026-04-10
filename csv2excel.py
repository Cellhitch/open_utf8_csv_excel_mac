import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

UTF8_BOM = b"\xef\xbb\xbf"


def _prepend_utf8_bom(csv_path: Path) -> None:
    """Ensure the file starts with UTF-8 BOM so Excel detects encoding correctly."""
    with csv_path.open("rb") as src:
        prefix = src.read(3)
        if prefix == UTF8_BOM:
            return
        fd, tmp_path = tempfile.mkstemp(
            dir=csv_path.parent, prefix=csv_path.name, suffix=".tmp"
        )
        try:
            with os.fdopen(fd, "wb") as out:
                out.write(UTF8_BOM)
                out.write(prefix)
                shutil.copyfileobj(src, out)
        except Exception:
            Path(tmp_path).unlink(missing_ok=True)
            raise
        os.replace(tmp_path, csv_path)


def _applescript_escape(path: str) -> str:
    return path.replace("\\", "\\\\").replace('"', '\\"')


def convert_and_open_excel(csv_path: Path) -> int:
    _prepend_utf8_bom(csv_path)

    if sys.platform != "darwin":
        print("Opening Excel is only supported on macOS.", file=sys.stderr)
        return 1

    posix = str(csv_path.resolve())
    quoted = _applescript_escape(posix)
    apple_script = f"""
    tell application "Microsoft Excel"
        launch
        delay 0.5
        activate
        open POSIX file "{quoted}"
    end tell
    """
    try:
        subprocess.run(
            ["osascript", "-e", apple_script],
            check=True,
            capture_output=True,
            text=True,
        )
    except subprocess.CalledProcessError as e:
        err = (e.stderr or e.stdout or str(e)).strip()
        print(f"Error opening Excel: {err}", file=sys.stderr)
        return 1
    print(f"Converted to UTF-8 with BOM and opened: {csv_path}")
    return 0


def main() -> int:
    if len(sys.argv) > 1:
        csv_file = sys.argv[1]
    else:
        try:
            from tkinter import Tk, filedialog
        except ImportError:
            print(
                "Usage: csv2excel.py <path-to.csv> (tkinter not available for file picker)",
                file=sys.stderr,
            )
            return 1
        root = Tk()
        root.withdraw()
        csv_file = filedialog.askopenfilename(filetypes=[("CSV files", "*.csv")])

    if not csv_file:
        print("No file selected.", file=sys.stderr)
        return 1

    path = Path(csv_file)
    if not path.is_file():
        print(f"File not found: {csv_file}", file=sys.stderr)
        return 1

    return convert_and_open_excel(path)


if __name__ == "__main__":
    raise SystemExit(main())
