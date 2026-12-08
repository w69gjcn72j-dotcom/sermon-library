#!/usr/bin/env python3
"""Add one week's studies to the sermon-library site WITHOUT the full Sermon folder.

Usage: python3 add-study-week.py SITE_DIR WEEK_DIR
  SITE_DIR  a checkout of the sermon-library repo
  WEEK_DIR  folder holding this week's study .docx (and kids .pdf) files

It reuses add-study.py's own parser and page renderer, so the pages are identical to a
full --rebuild, but it keeps every study already listed on bible-studies.html and only
adds the new ones (numbered after the last of each kind)."""
import sys, os, json, re, shutil, tempfile, importlib.util, datetime, subprocess
sys.dont_write_bytecode = True   # leave no __pycache__ in the repo
site, week = map(os.path.abspath, sys.argv[1:3])
# add-study.py looks for a folder with "New Testament" in it: give it an empty one
fake = tempfile.mkdtemp(); os.makedirs(os.path.join(fake, "New Testament"))
os.environ["SERMON_DIR"] = fake
spec = importlib.util.spec_from_file_location("addstudy", os.path.join(site, "add-study.py"))
A = importlib.util.module_from_spec(spec); spec.loader.exec_module(A)

def rows(path):
    src = open(path, encoding="utf-8").read()
    m = re.search(r"const STUDIES = \[\n(.*?)\n\];", src, re.S)
    return [json.loads(l.rstrip(",")) for l in m.group(1).split("\n") if l.strip()] if m else []

old_en, old_cn = rows(A.INDEX_EN), rows(A.INDEX_CN)
by_prefix = {c[1]: c for c in A.COLLECTIONS}
def coll(prefix):
    c = by_prefix[prefix]; return {"match": c[0], "prefix": c[1], "short": c[2], "long": c[3], "cn": c[4]}

# parse this week's docs with add-study.py's own classifier and parser
docs = []
for root, _, files in os.walk(week):
    for f in sorted(files):
        p = os.path.join(root, f)
        if f.endswith(".docx") and not f.startswith("~$") and A.classify(p):
            low = f.lower()
            if low.endswith("_handout.docx") or low.endswith("_cn.docx") or "kids_upper_" in low:
                continue
            docs.append(p)
new = []
for p in docs:
    e = A.parse(p)
    k = (e["coll"]["prefix"], e["ref"].lower(), e["title"].lower())
    if any((r["c"], r["r"].lower(), r["t"].lower()) == k for r in old_en):
        print("already on the site, skipped:", os.path.basename(p)); continue
    new.append(e)

last = {}
for r in old_en: last[r["c"]] = max(last.get(r["c"], 0), r["n"])
for e in sorted(new, key=lambda e: (e["coll"]["prefix"], e["date"], e["title"])):
    pfx = e["coll"]["prefix"]; last[pfx] = last.get(pfx, 0) + 1
    e["n"] = last[pfx]; e["file"] = "%s-%03d-%s.html" % (pfx, e["n"], A.slugify(e["title"]))
    open(os.path.join(site, e["file"]), "w", encoding="utf-8").write(A.render_page(e))
    print("new page:", e["file"])
A.copy_kids_files(new)

new_cn = []
for e in new:
    src = A.cn_path(e)
    if not src: continue
    data = json.load(open(src, encoding="utf-8"))
    open(os.path.join(site, A.cn_file(e)), "w", encoding="utf-8").write(A.render_cn_page(e, data))
    ce = dict(e); ce.update(title=data["title"], ref=data.get("ref", e["ref"]), idea=data.get("idea", ""),
                            note=data.get("note", e["note"]), file=A.cn_file(e))
    new_cn.append(ce); print("new Chinese page:", ce["file"])

def as_entry(r):
    return {"n": r["n"], "coll": coll(r["c"]), "title": r["t"], "ref": r["r"],
            "date": datetime.date.fromisoformat(r["d"]), "note": r["note"], "idea": r["idea"], "file": r["u"]}
key = lambda e: (e["date"], e["coll"]["prefix"])
A.write_index(sorted([as_entry(r) for r in old_en] + new, key=key, reverse=True), A.INDEX_EN)
A.write_index(sorted([as_entry(r) for r in old_cn] + new_cn, key=key, reverse=True), A.INDEX_CN)
A.write_collection_pages()
subprocess.run([sys.executable, os.path.join(site, "add-menu.py")], cwd=site, check=False)
print("added %d studies (%d Chinese)" % (len(new), len(new_cn)))
