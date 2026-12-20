"""Number citations by first appearance and append the reference list.

usage: python3 -I cite.py <draft.md> <refs.json> <out.md>
Citations are written as [@key] or [@key1; @key2] in the draft; the list replaces [[REFS]].
"""
import json
import re
import sys

draft, refs, out = sys.argv[1:4]
text = open(draft, encoding="utf-8").read()
db = json.load(open(refs, encoding="utf-8"))
order = []


def number(m):
    nums = []
    for key in re.findall(r"@([\w-]+)", m.group(1)):
        if key not in db:
            sys.exit(f"unknown reference key: {key}")
        if key not in order:
            order.append(key)
        nums.append(order.index(key) + 1)
    nums = sorted(set(nums))
    parts, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        parts.append(f"{nums[i]}–{nums[j]}" if j - i >= 2 else ", ".join(str(n) for n in nums[i:j + 1]))
        i = j + 1
    return "[" + ", ".join(parts) + "]"


body = re.sub(r"\[(@[\w-]+(?:;\s*@[\w-]+)*)\]", number, text)
listing = "\n".join(f"{n}. {db[k]}" for n, k in enumerate(order, start=1))
body = body.replace("[[REFS]]", listing)
open(out, "w", encoding="utf-8").write(body)
unused = sorted(set(db) - set(order))
print(f"{len(order)} references cited; unused keys: {', '.join(unused) or 'none'}")
