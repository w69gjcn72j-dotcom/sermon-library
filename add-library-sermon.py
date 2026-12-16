#!/usr/bin/env python3
"""Add one preached sermon to the public sermon library (library.html + its own page),
and drop any public sermon older than the two-year window. Never touches index.html.

Usage: python3 add-library-sermon.py SITE_DIR SERMON_JSON [--today YYYY-MM-DD]

library.html is bilingual (English / 简体中文): each chip, book name and count carries
<span class="en">…</span><span class="zh" lang="zh-Hans">…</span>, and SERMON_CONTEXT_ZH holds the
Chinese summaries in the same order as SERMON_CONTEXT. Optional Chinese fields in SERMON_JSON:
"title_zh", "note_zh", "big_idea_zh", "summary_zh" (the English is used where one is missing),
and "lang": "zh" for a sermon preached in Chinese (its own page is then marked as Chinese).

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
                  r'<div class="sermon-ref">(.*?)</div><div class="sermon-name">(.*)</div></div>\s*$')
ZH_BOOKS = dict(zip(BOOKS, ["创世记","出埃及记","利未记","民数记","申命记","约书亚记","士师记","路得记","撒母耳记上","撒母耳记下",
 "列王纪上","列王纪下","历代志上","历代志下","以斯拉记","尼希米记","以斯帖记","约伯记","诗篇","箴言",
 "传道书","雅歌","以赛亚书","耶利米书","耶利米哀歌","以西结书","但以理书","何西阿书","约珥书","阿摩司书",
 "俄巴底亚书","约拿书","弥迦书","那鸿书","哈巴谷书","西番雅书","哈该书","撒迦利亚书","玛拉基书","马太福音","马可福音",
 "路加福音","约翰福音","使徒行传","罗马书","哥林多前书","哥林多后书","加拉太书","以弗所书","腓立比书",
 "歌罗西书","帖撒罗尼迦前书","帖撒罗尼迦后书","提摩太前书","提摩太后书","提多书","腓利门书","希伯来书",
 "雅各书","彼得前书","彼得后书","约翰一书","约翰二书","约翰三书","犹大书","启示录"]))
NAME_ZH = {"Bishop Michael Stead": "史德主教", "Jerry Zhu": "朱牧师"}   # guest names as shown in Chinese notes
TESTAMENT_ZH = {"Old Testament": "旧约", "New Testament": "新约"}

def bi(en_html, zh_html):
    return '<span class="en">%s</span><span class="zh" lang="zh-Hans">%s</span>' % (en_html, zh_html)
def en_part(s): return s.split('<span class="zh"')[0]
def ref_zh(ref):
    r = re.sub(r"\bPsalm\b", "Psalms", ref)
    for b in sorted(BOOKS, key=len, reverse=True):
        if r.startswith(b + " ") or r == b: return ZH_BOOKS[b] + r[len(b):]
    return ref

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
    s = en_part(s)
    s = re.sub(r'<span class="note">.*?</span>', "", s)
    return html.unescape(re.sub(r"<[^>]+>", "", s)).strip()
def esc(s): return html.escape(s, quote=True).replace("&#x27;", "&#x27;")

def read(src):
    lines = src.split("\n"); items = []; book = None; test = ""
    for i, l in enumerate(lines):
        t = re.search(r'testament-label">(?:<span class="en">)?([^<]+)<', l)
        if t: test = t.group(1)
        b = re.search(r'class="book-name">(?:<span class="en">)?([^<]+)<', l)
        if b: book = b.group(1)
        m = ITEM.match(l)
        if m:
            items.append(dict(line=i, page=m.group(2) or "", date=m.group(3) or "", when=parse_long(m.group(3)),
                              ref=strip_tags(m.group(5)), title=strip_tags(m.group(6)), book=book, testament=test))
    cs = src.find("const SERMON_CONTEXT = `"); entries = []; ce = -1
    if cs >= 0:
        ce = src.find("\n`;", cs); body = src[src.find("`", cs) + 1:ce]
        for e in re.split(r"\n(?=\[\w+\] )", body):
            e = re.sub(r"\n+═══[^\n]*═══\s*$", "", e.strip())
            hm = re.match(r'^\[\w+\]\s+(.+?)\s+—\s+"(.+?)"([^\n]*)\n?([\s\S]*)$', e)
            if hm: entries.append(dict(ref=hm.group(1), title=hm.group(2), tail=hm.group(3), body=hm.group(4)))
    # the Chinese summaries sit in the same order as the English ones
    zs = src.find("const SERMON_CONTEXT_ZH = `")
    if zs >= 0:
        zbody = src[src.find("`", zs) + 1:src.find("\n`;", zs)]
        zh = []
        for e in re.split(r"\n(?=\[\w+\] )", zbody):
            e = re.sub(r"\n+═══[^\n]*═══\s*$", "", e.strip())
            if re.match(r"^\[\w+\]", e): zh.append(e)
        if len(zh) == len(entries):
            for e, z in zip(entries, zh): e["zh"] = z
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
    if spec.get("note_zh"): note_zh = "（%s）" % spec["note_zh"].strip("（）() ")
    elif not guest: note_zh = "（%d）" % preached.year
    elif short.lower() == "guest preacher": note_zh = "（客座讲道，%d）" % preached.year
    else: note_zh = "（%s，%d）" % (NAME_ZH.get(short, short), preached.year)
    title_zh = (spec.get("title_zh") or "").strip() or title
    yt = spec.get("yt", "") if str(spec.get("yt", "")).startswith("https://") else ""
    new_html = '<div class="sermon-item" data-page="%s" data-date="%s"%s><div class="sermon-ref">%s</div><div class="sermon-name">%s</div></div>' % (
        esc(page), long_date(preached), ' data-yt="%s"' % esc(yt) if yt else "", bi(esc(passage), esc(ref_zh(passage))),
        bi('%s <span class="note">%s</span>' % (esc(title), esc(note)), '%s <span class="note">%s</span>' % (esc(title_zh), esc(note_zh))))
    drop = {it["line"] for it in removed}
    ls = [l for i, l in enumerate(lines) if i not in drop]
    if add:
        bk = next((i for i, l in enumerate(ls) if re.search(r'class="book-name">(?:<span class="en">)?%s<' % re.escape(sr[0]), l)), -1)
        if bk >= 0:
            bs = next(i for i in range(bk, len(ls)) if 'class="book-body"' in ls[i])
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
                      '              <span class="book-arrow">▸</span>', '              <span class="book-name">%s</span>' % bi(sr[0], ZH_BOOKS[sr[0]]),
                      '              <span class="book-count">%s</span>' % bi("1 sermon", "1 篇"), '            </div>', '            <div class="book-body">',
                      '            ' + new_html, '            </div>', '          </div>']
            ins = -1
            for i, l in enumerate(ls):
                b = re.search(r'class="book-name">(?:<span class="en">)?([^<]+)<', l)
                if b and b.group(1) in BOOKS and BOOKS.index(b.group(1)) > idx and (BOOKS.index(b.group(1)) < 39) == ot:
                    ins = i
                    while ins > 0 and 'class="book-folder"' not in ls[ins]: ins -= 1
                    break
            if ins < 0:
                lab = next(i for i, l in enumerate(ls) if re.search(r'testament-label">(?:<span class="en">)?%s Testament' % ("Old" if ot else "New"), l))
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
                        ls[k] = re.sub(r">\d+ 篇<", ">%d 篇<" % n, ls[k])
        i -= 1
    out = "\n".join(ls)
    # rebuild SERMON_CONTEXT in list order, renumbered
    lines2, items2, _, cs, ce = read(out); ctx = []; ctx_zh = []; test = ""; usedE = set()
    tick = lambda t: t.replace("`", "'").replace("${", "$\\{")
    for n, it in enumerate(items2, 1):
        if it["testament"] != test:
            test = it["testament"]; ctx.append("═══ %s ═══" % test.upper())
            ctx_zh.append("═══ %s ═══" % TESTAMENT_ZH.get(test, test))
        if add and lines2[it["line"]].strip() == new_html:
            e = dict(ref=hy(passage), title=title, tail=" " + note,
                     body="Big Idea: %s\n%s" % (spec["big_idea"].strip(), spec["summary"].strip()),
                     zh='[0] %s — "%s"%s\n中心思想：%s\n%s' % (hy(ref_zh(passage)), title_zh, note_zh,
                        (spec.get("big_idea_zh") or spec["big_idea"]).strip(), (spec.get("summary_zh") or spec["summary"]).strip()))
        else:
            e = match_entry(entries, it, usedE)
            if not e:
                issues.append("no summary entry for " + it["ref"]); e = dict(ref=hy(it["ref"]), title=it["title"], tail="", body="")
        txt = ('[%d] %s — "%s"%s\n%s' % (n, e["ref"], e["title"], e["tail"], e["body"])).strip()
        ctx.append(tick(txt))
        zt = e.get("zh") or ('[0] %s — "%s"%s\n%s' % (hy(ref_zh(e["ref"])), e["title"], e["tail"], e["body"]))
        ctx_zh.append(tick(re.sub(r"^\[\w+\]", "[%d]" % n, zt.strip())))
    if cs >= 0:
        op = out.find("`", cs) + 1
        out = out[:op] + "\n" + "\n\n".join(ctx) + out[ce:]
    zs = out.find("const SERMON_CONTEXT_ZH = `")
    if zs >= 0:
        op = out.find("`", zs) + 1; ze = out.find("\n`;", zs)
        out = out[:op] + "\n" + "\n\n".join(ctx_zh) + out[ze:]
    total = len(items2)
    out = re.sub(r"A library of \d+ sermon manuscripts", "A library of %d sermon manuscripts" % total, out)
    out = re.sub(r"— \d+ sources", "— %d sources" % total, out)
    out = re.sub(r"共 \d+ 篇", "共 %d 篇" % total, out)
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
        if spec.get("lang") == "zh":
            head = re.sub(r'<html lang="[^"]*">', '<html lang="zh-Hans">', head, count=1)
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
