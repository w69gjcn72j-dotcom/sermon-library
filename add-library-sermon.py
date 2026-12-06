#!/usr/bin/env python3
"""Add one preached sermon to the public sermon library (library.html + its own page),
and drop any public sermon older than the two-year window. Never touches index.html.

Usage: python3 add-library-sermon.py SITE_DIR SERMON_JSON [--today YYYY-MM-DD]

SERMON_JSON: {"passage": "Luke 7:31–50", "title": "...", "date": "2026-12-06", "preacher": "Rev Jerry Zhu" (optional;
              leave out or give David Yung for David's own sermons),
              "big_idea": "...", "summary": "...", "yt": "https://... or empty",
              "paragraphs": [{"kind": "heading"|"body", "text": "..."}, ...]}

Prints a JSON report: added page, removed pages, totals, issues."""
import sys, os, re, json, html, datetime, glob

sys.dont_write_bytecode = True
MONTHS = ["January","February","March","April","May","June","July","August",
          "September","October","November","December"]
BOOKS = ["Genesis","Exodus","Leviticus","Numbers","Deuteronomy","Joshua","Judges","Ruth","1 Samuel","2 Samuel",
 "1 Kings","2 Kings","1 Chronicles","2 Chronicles","Ezra","Nehemiah","Esther","Job","Psalms","Proverbs",
 "Ecclesiastes","Song of Songs","Isaiah","Jeremiah","Lamentations","Ezekiel","Daniel","Hosea","Joel","Amos",
 "Obadiah","Jonah","Micah","Nahum","Habakkuk","Zephaniah","Haggai","Zechariah","Malachi","Matthew","Mark",
 "Luke","John","Acts","Romans","1 Corinthians","2 Corinthians","Galatians","Ephesians","Philippians",
 "Colossians","1 Thessalonians","2 Thessalonians","1 Timothy","2 Timothy","Titus","Philemon","Hebrews",
 "James","1 Peter","2 Peter","1 John","2 John","3 John","Jude","Revelation"]
ITEM = re.compile(r'^(\s*)<div class="sermon-item"(?: data-page="([^"]+)" data-date="([^"]+)"(?: data-yt="([^"]*)")?)?>'
                  r'<div class="sermon-ref">([^<]*)</div><div class="sermon-name">(.*)</div></div>\s*$')

def hy(s): return re.sub("[–—]", "-", s)
def en(s): return re.sub(r"(\d)\s*-\s*(\d)", "\\1–\\2", s)
def long_date(d): return "%d %s %d" % (d.day, MONTHS[d.month - 1], d.year)
def parse_long(s):
    m = re.search(r"(\d{1,2})\s+([A-Z][a-z]+)\s+(\d{4})", s or "")
    return datetime.date(int(m.group(3)), MONTHS.index(m.group(2)) + 1, int(m.group(1))) if m and m.group(2) in MONTHS else None
def split_ref(ref):
    r = re.sub(r"\bPsalm\b", "Psalms", ref.strip())
    m = re.match(r"^((?:[1-3]\s)?[A-Za-z ]+?)\s+(\d+)(?::(\d+))?", r)
    if not m: return None
    book = next((b for b in BOOKS if b.lower() == m.group(1).strip().lower()), None)
    return (book, int(m.group(2)), int(m.group(3) or 0)) if book else None
def strip_tags(s):
    s = re.sub(r'<span class="note">.*?</span>', "", s)
    return html.unescape(re.sub(r"<[^>]+>", "", s)).strip()
def esc(s): return html.escape(s, quote=True).replace("&#x27;", "&#x27;")

def read(src):
    lines = src.split("\n"); items = []; book = None; test = ""
    for i, l in enumerate(lines):
        t = re.search(r'testament-label">([^<]+)<', l)
        if t: test = t.group(1)
        b = re.search(r'class="book-name">([^<]+)<', l)
        if b: book = b.group(1)
        m = ITEM.match(l)
        if m:
            items.append(dict(line=i, page=m.group(2) or "", date=m.group(3) or "", when=parse_long(m.group(3)),
                              ref=m.group(5), title=strip_tags(m.group(6)), book=book, testament=test))
    cs = src.find("const SERMON_CONTEXT = `"); entries = []; ce = -1
    if cs >= 0:
        ce = src.find("\n`;", cs); body = src[src.find("`", cs) + 1:ce]
        for e in re.split(r"\n(?=\[\w+\] )", body):
            e = re.sub(r"\n+═══[^\n]*═══\s*$", "", e.strip())
            hm = re.match(r'^\[\w+\]\s+(.+?)\s+—\s+"(.+?)"([^\n]*)\n?([\s\S]*)$', e)
            if hm: entries.append(dict(ref=hm.group(1), title=hm.group(2), tail=hm.group(3), body=hm.group(4)))
    return lines, items, entries, cs, ce

def match_entry(entries, it, used):
    r = re.sub(r"\s+", " ", hy(it["ref"])); t = it["title"].lower()
    R = lambda e: re.sub(r"\s*\(.*$", "", re.sub(r"\s+", " ", hy(e["ref"])))
    for test in (lambda e: R(e) == r and e["title"].lower() == t, lambda e: e["title"].lower() == t, lambda e: R(e) == r):
        for e in entries:
            if id(e) not in used and test(e):
                used.add(id(e)); return e
    return None

def folder_end(ls, i):
    depth = 0
    for j in range(i, len(ls)):
        depth += len(re.findall(r"<div\b", ls[j])) - len(re.findall(r"</div>", ls[j]))
        if depth <= 0 and j > i: return j
    return len(ls) - 1

def main():
    site, spec = sys.argv[1], json.load(open(sys.argv[2], encoding="utf-8"))
    today = datetime.date.fromisoformat(sys.argv[sys.argv.index("--today") + 1]) if "--today" in sys.argv else datetime.date.today()
    try: cut = today.replace(year=today.year - 2)
    except ValueError: cut = today.replace(year=today.year - 2, day=28)
    path = os.path.join(site, "library.html"); src = open(path, encoding="utf-8").read()
    lines, items, entries, _, _ = read(src); issues = []
    passage, title = en(spec["passage"]), spec["title"].strip()
    preached = datetime.date.fromisoformat(spec["date"])
    sr = split_ref(passage)
    if not sr: sys.exit("can't read book and chapter from %r" % passage)
    removed = [it for it in items if it["when"] and it["when"] < cut]
    add = preached >= cut and not any(it["title"].lower() == title.lower() and hy(it["ref"]) == hy(passage) for it in items)
    if not add and preached >= cut: issues.append("already in library.html; not added again")
    # page number: straight after the previous sermon in the same book, else the next free number
    used = {int(it["page"][:3]) for it in items if it["page"][:3].isdigit()}
    used |= {int(os.path.basename(f)[:3]) for f in glob.glob(os.path.join(site, "[0-9][0-9][0-9]-*.html"))}
    same = [(split_ref(it["ref"]), it) for it in items if it["book"] == sr[0]]
    before = [it for r, it in same if r and (r[1], r[2]) <= (sr[1], sr[2])]
    num = int(before[-1]["page"][:3]) + 1 if before and before[-1]["page"][:3].isdigit() else 0
    if not num: num = max(used) + 1
    # Page numbers follow the master library's order, so a sermon added in the middle
    # pushes every later page up by one (as the Monday library routine does).
    shifted = []
    if add:
        for it in sorted(items, key=lambda it: -int(it["page"][:3]) if it["page"][:3].isdigit() else 0):
            n0 = int(it["page"][:3]) if it["page"][:3].isdigit() else 0
            if n0 >= num and it not in removed:
                newp = "%03d%s" % (n0 + 1, it["page"][3:])
                shifted.append((it["page"], newp))
                lines[it["line"]] = lines[it["line"]].replace('data-page="%s"' % it["page"], 'data-page="%s"' % newp)
                it["page"] = newp
    slug = re.sub(r"^-|-$", "", re.sub(r"[^a-z0-9]+", "-", re.sub(r"[’']", "", title.lower())))[:60] or "sermon"
    page = "%03d-%s.html" % (num, slug)
    preacher = (spec.get("preacher") or "").strip()
    guest = preacher and not re.search(r"david\s+yung", preacher, re.I)
    short = re.sub(r"^(Rev(d)?\.?|Revd|Pastor|Dr\.?|Mr\.?|Ms\.?|Mrs\.?)\s+", "", preacher) if guest else ""
    note = "(%s, %d)" % (short, preached.year) if guest else "(%d)" % preached.year
    yt = spec.get("yt", "") if str(spec.get("yt", "")).startswith("https://") else ""
    new_html = '<div class="sermon-item" data-page="%s" data-date="%s"%s><div class="sermon-ref">%s</div><div class="sermon-name">%s <span class="note">%s</span></div></div>' % (
        esc(page), long_date(preached), ' data-yt="%s"' % esc(yt) if yt else "", esc(passage), esc(title), esc(note))
    drop = {it["line"] for it in removed}
    ls = [l for i, l in enumerate(lines) if i not in drop]
    if add:
        bi = next((i for i, l in enumerate(ls) if '<span class="book-name">%s</span>' % sr[0] in l), -1)
        if bi >= 0:
            bs = next(i for i in range(bi, len(ls)) if 'class="book-body"' in ls[i])
            close = bs + 1
            while close < len(ls) and ITEM.match(ls[close]): close += 1
            at = close
            for i in range(bs + 1, close):
                r = split_ref(ITEM.match(ls[i]).group(5))
                if r and (r[1], r[2]) > (sr[1], sr[2]): at = i; break
            indent = ITEM.match(ls[bs + 1]).group(1) if bs + 1 < close else "            "
            ls.insert(at, indent + new_html)
        else:
            idx, ot = BOOKS.index(sr[0]), BOOKS.index(sr[0]) < 39
            folder = ['          <div class="book-folder">', '            <div class="book-head" onclick="toggleBook(this)">',
                      '              <span class="book-arrow">▸</span>', '              <span class="book-name">%s</span>' % sr[0],
                      '              <span class="book-count">1 sermon</span>', '            </div>', '            <div class="book-body">',
                      '            ' + new_html, '            </div>', '          </div>']
            ins = -1
            for i, l in enumerate(ls):
                b = re.search(r'class="book-name">([^<]+)<', l)
                if b and b.group(1) in BOOKS and BOOKS.index(b.group(1)) > idx and (BOOKS.index(b.group(1)) < 39) == ot:
                    ins = i
                    while ins > 0 and 'class="book-folder"' not in ls[ins]: ins -= 1
                    break
            if ins < 0:
                lab = next(i for i, l in enumerate(ls) if 'testament-label">%s Testament' % ("Old" if ot else "New") in l)
                sl = next(i for i in range(lab, len(ls)) if 'class="sermon-list"' in ls[i])
                ins = folder_end(ls, sl)
            ls[ins:ins] = folder
    # tidy book folders: drop empty ones, recount the rest
    i = len(ls) - 1
    while i >= 0:
        if 'class="book-folder"' in ls[i]:
            j = folder_end(ls, i); n = sum(1 for l in ls[i:j + 1] if ITEM.match(l))
            if not n: del ls[i:j + 1]
            else:
                for k in range(i, j):
                    if 'class="book-count"' in ls[k]:
                        ls[k] = re.sub(r">\d+ sermons?<", ">%d sermon%s<" % (n, "" if n == 1 else "s"), ls[k])
        i -= 1
    out = "\n".join(ls)
    # rebuild SERMON_CONTEXT in list order, renumbered
    lines2, items2, _, cs, ce = read(out); ctx = []; test = ""; usedE = set()
    for n, it in enumerate(items2, 1):
        if it["testament"] != test:
            test = it["testament"]; ctx.append("═══ %s ═══" % test.upper())
        if add and lines2[it["line"]].strip() == new_html:
            e = dict(ref=hy(passage), title=title, tail=" " + note,
                     body="Big Idea: %s\n%s" % (spec["big_idea"].strip(), spec["summary"].strip()))
        else:
            e = match_entry(entries, it, usedE)
            if not e:
                issues.append("no summary entry for " + it["ref"]); e = dict(ref=hy(it["ref"]), title=it["title"], tail="", body="")
        txt = ('[%d] %s — "%s"%s\n%s' % (n, e["ref"], e["title"], e["tail"], e["body"])).strip()
        ctx.append(txt.replace("`", "'").replace("${", "$\\{"))
    if cs >= 0:
        op = out.find("`", cs) + 1
        out = out[:op] + "\n" + "\n\n".join(ctx) + out[ce:]
    total = len(items2)
    out = re.sub(r"A library of \d+ sermon manuscripts", "A library of %d sermon manuscripts" % total, out)
    out = re.sub(r"— \d+ sources", "— %d sources" % total, out)
    if '<meta name="robots" content="noindex, nofollow">' not in out:
        out = out.replace("<head>", '<head>\n<meta name="robots" content="noindex, nofollow">', 1)
    _, items3, entries3, _, _ = read(out)
    if len(items3) != len(entries3): issues.append("%d sermons but %d summary entries" % (len(items3), len(entries3)))
    open(path, "w", encoding="utf-8").write(out)
    for it in removed:
        p = os.path.join(site, it["page"])
        if it["page"] and os.path.exists(p): os.remove(p)
    for a, b in shifted:   # highest first, so no rename lands on a page not yet moved
        if os.path.exists(os.path.join(site, a)): os.rename(os.path.join(site, a), os.path.join(site, b))
    if add:   # the sermon's own page, in the same format as the existing ones
        tpl = sorted(glob.glob(os.path.join(site, "[0-9][0-9][0-9]-*.html")))[0]
        head = open(tpl, encoding="utf-8").read().split("<body>")[0]
        head = re.sub(r"<title>.*?</title>", "<title>%s — St Paul&#x27;s Anglican Kogarah</title>" % esc(title), head, flags=re.S)
        if '<meta name="robots" content="noindex, nofollow">' not in head:
            head = head.replace("<head>", '<head>\n<meta name="robots" content="noindex, nofollow">', 1)
        paras = spec.get("paragraphs", [])
        while paras and (paras[0]["text"].strip() in (title, passage) or hy(paras[0]["text"].strip()) == hy(passage)
                         or paras[0]["text"].lower().startswith("big idea")):
            paras = paras[1:]
        body = "\n".join("    <h2>%s</h2>" % esc(p["text"]) if p.get("kind") == "heading" else "    <p>%s</p>" % esc(p["text"]) for p in paras)
        pg = (head.rstrip() + "\n<body>\n<div class=\"wrap\">\n  <a class=\"back\" href=\"library.html\">← Sermon Library</a>\n"
              "  <h1>%s</h1>\n  <div class=\"meta\">%s · <span class='note'>Preached " + ("by %s " % esc(preacher) if guest else "") + "at St Paul's Kogarah on %s</span></div>\n"
              "  <div class=\"bigidea\"><b>Big Idea</b>%s</div>\n  <div class=\"ms\">\n%s\n  </div>\n"
              "  <footer>Soli Deo Gloria · <span>St Paul's Anglican Kogarah</span></footer>\n</div>\n</body>\n</html>\n") % (
            esc(title), esc(hy(passage)), long_date(preached), esc(spec["big_idea"].strip()), body)
        open(os.path.join(site, page), "w", encoding="utf-8").write(pg)
    print(json.dumps(dict(added=page if add else None, removed=[it["page"] for it in removed], renumbered=len(shifted),
                          removed_refs=["%s (%s)" % (it["ref"], it["date"]) for it in removed],
                          total=total, yt_missing=add and not yt, issues=issues), ensure_ascii=False, indent=1))

if __name__ == "__main__":
    main()
