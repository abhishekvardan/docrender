"""Convert each file given on the command line with Microsoft MarkItDown; write <out_dir>/<name>.md.

Usage: python markitdown_run.py <out_dir> <file> [<file> ...]
"""
import pathlib
import sys
import time

from markitdown import MarkItDown

out = pathlib.Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)
md = MarkItDown()
for f in sys.argv[2:]:
    p = pathlib.Path(f)
    t0 = time.perf_counter()
    try:
        text = md.convert(str(p)).text_content
    except Exception as e:  # report, don't hide
        text = f"[markitdown error: {type(e).__name__}: {e}]"
    ms = (time.perf_counter() - t0) * 1000
    (out / f"{p.name}.md").write_text(text, encoding="utf-8")
    print(f"{p.name}\t{ms:.0f}")
