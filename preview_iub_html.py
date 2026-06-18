"""Deprecated: use `python app.py --preview-html` (live data + dark/light CSS)."""
import subprocess
import sys

if __name__ == "__main__":
    raise SystemExit(
        subprocess.call([sys.executable, "app.py", "--preview-html"], cwd=__import__("pathlib").Path(__file__).parent)
    )
