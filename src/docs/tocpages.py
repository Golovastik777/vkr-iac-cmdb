"""Find the page of every contents entry in a rendered PDF.

usage: python3 -I tocpages.py <report.md> <pages_text.json> <out_pages.json>
pages_text.json comes from pdftext.swift. Headings are searched in order, starting after the
contents page, ignoring case and whitespace, so a heading that wraps over two lines is found too.
"""
import json
import re
import sys

md, text_json, out = sys.argv[1:4]
pages = [re.sub(r"\s+", "", p).lower() for p in json.load(open(text_json, encoding="utf-8"))]
heads = [m.group(2).strip() for m in re.finditer(r"^(#{1,2}) (.+)$", open(md, encoding="utf-8").read(), re.M)]
toc_page = next(i for i, p in enumerate(pages) if p.startswith("содержание") or "содержание" in p[:40])
result, start = {}, toc_page + 1
for h in heads:
    if h == "СОДЕРЖАНИЕ":
        continue
    key = re.sub(r"\s+", "", h).lower()
    found = next((i for i in range(start, len(pages)) if key in pages[i]), None)
    if found is None:
        sys.exit(f"heading not found after page {start + 1}: {h}")
    result[h] = found + 1
    start = found
json.dump(result, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
for h, p in result.items():
    print(f"{p:>3}  {h}")
