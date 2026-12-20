"""Slim the ITMO template: keep chosen slides and layouts, drop every unreachable part.

usage: python3 -I slim.py <unpacked_dir> <keep_slides,comma> <keep_layouts,comma>
"""
import os
import posixpath
import re
import sys

root, keep_slides, keep_layouts = sys.argv[1], sys.argv[2].split(","), sys.argv[3].split(",")
P = lambda *a: os.path.join(root, *a)


def read(p):
    with open(P(p), encoding="utf-8") as f:
        return f.read()


def write(p, s):
    with open(P(p), "w", encoding="utf-8") as f:
        f.write(s)


def rels_path(part):
    d, b = posixpath.split(part)
    return posixpath.join(d, "_rels", b + ".rels")


def rel_targets(part):
    rp = rels_path(part)
    if not os.path.exists(P(rp)):
        return []
    out = []
    for m in re.finditer(r'<Relationship [^>]*?Target="([^"]+)"[^>]*?/>', read(rp)):
        tag = m.group(0)
        if 'TargetMode="External"' in tag:
            continue
        out.append(posixpath.normpath(posixpath.join(posixpath.dirname(part), m.group(1))).lstrip("/"))
    return out


# 1. presentation.xml: keep only chosen slides in sldIdLst
pres_rels = read("ppt/_rels/presentation.xml.rels")
rid_target = dict(re.findall(r'Id="(rId\d+)"[^>]*?Target="([^"]+)"', pres_rels))
rid_target.update({k: v for v, k in re.findall(r'Target="([^"]+)"[^>]*?Id="(rId\d+)"', pres_rels)})
pres = read("ppt/presentation.xml")


def keep_sld(m):
    rid = m.group(1)
    name = posixpath.basename(rid_target[rid]).replace(".xml", "")
    return m.group(0) if name in keep_slides else ""


pres = re.sub(r'<p:sldId [^>]*r:id="(rId\d+)"/>', keep_sld, pres)
write("ppt/presentation.xml", pres)
kept_rids = re.findall(r'<p:sldId [^>]*r:id="(rId\d+)"/>', pres)
pres_rels = re.sub(
    r'<Relationship [^>]*/>',
    lambda m: m.group(0)
    if "relationships/slide\"" not in m.group(0) or re.search(r'Id="(rId\d+)"', m.group(0)).group(1) in kept_rids
    else "",
    pres_rels,
)
write("ppt/_rels/presentation.xml.rels", pres_rels)

# 2. master: keep only chosen layouts
mrels_p = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
mrels = read(mrels_p)
keep_lr = set()
for m in re.finditer(r'<Relationship [^>]*/>', mrels):
    tag = m.group(0)
    t = re.search(r'Target="([^"]+)"', tag).group(1)
    if "slideLayout" in t and posixpath.basename(t).replace(".xml", "") not in keep_layouts:
        mrels = mrels.replace(tag, "")
    elif "slideLayout" in t:
        keep_lr.add(re.search(r'Id="(rId\d+)"', tag).group(1))
write(mrels_p, mrels)
master = read("ppt/slideMasters/slideMaster1.xml")
master = re.sub(r'<p:sldLayoutId [^>]*r:id="(rId\d+)"/>', lambda m: m.group(0) if m.group(1) in keep_lr else "", master)
write("ppt/slideMasters/slideMaster1.xml", master)

# 3. reachability from the package root
reach, todo = set(), ["", ]
root_rels = read("_rels/.rels")
todo = [t.lstrip("/") for t in re.findall(r'Target="([^"]+)"', root_rels)]
while todo:
    part = todo.pop()
    if part in reach or not os.path.exists(P(part)):
        continue
    reach.add(part)
    todo.extend(rel_targets(part))

# 4. delete unreachable parts and their rels, prune content types
removed = []
for d, _, files in os.walk(root):
    for fn in files:
        rel = os.path.relpath(os.path.join(d, fn), root).replace(os.sep, "/")
        if rel == "[Content_Types].xml" or rel.startswith("_rels/"):
            continue
        if rel.endswith(".rels"):
            owner = posixpath.join(posixpath.dirname(posixpath.dirname(rel)), posixpath.basename(rel)[:-5])
            if owner not in reach:
                os.remove(os.path.join(d, fn))
            continue
        if rel not in reach:
            os.remove(os.path.join(d, fn))
            removed.append(rel)
ct = read("[Content_Types].xml")
ct = re.sub(r'<Override PartName="/([^"]+)"[^>]*/>', lambda m: m.group(0) if m.group(1) in reach else "", ct)
write("[Content_Types].xml", ct)
print("kept parts:", len(reach), "removed:", len(removed))
print("kept media:", sorted(p for p in reach if "/media/" in p))
print("kept layouts:", sorted(p for p in reach if "slideLayouts/" in p))
print("kept slides:", sorted(p for p in reach if "/slides/" in p))
