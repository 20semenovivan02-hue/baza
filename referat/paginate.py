# -*- coding: utf-8 -*-
"""Определяет номера страниц заголовков по PDF, полученному из .docx."""
import json
import re
import subprocess
import sys
from pathlib import Path

from content import BODY

docx = Path(sys.argv[1])
outdir = docx.parent / "pdf"
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(docx)],
               check=True, capture_output=True)
pdf = outdir / (docx.stem + ".pdf")
text = subprocess.run(["pdftotext", "-layout", str(pdf), "-"], check=True,
                      capture_output=True, text=True).stdout
pages = text.split("\f")


def norm(s):
    return re.sub(r"\s+", " ", s).strip()


titles = [t for k, t in BODY if k in ("h1", "h2")] + ["Список использованной литературы"]
result = {}
start = max(i for i, p in enumerate(pages) if "......" in p) + 1
for title in titles:
    probe = norm(title)[:60]
    for i in range(start, len(pages)):
        if probe in norm(pages[i]):
            result[title] = i + 1
            start = i
            break
    else:
        raise SystemExit(f"Не найден заголовок: {title}")

print(f"Всего страниц: {len([p for p in pages if p.strip()])}")
for t, n in result.items():
    print(n, t[:80])
Path(docx.parent / "toc.json").write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
