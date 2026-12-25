"""Build help.html from the articles in docs/wiki (standard library only).
Run after editing an article:  python3 Scripts/build_help.py"""
import html, os, re

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(BASE, "docs", "wiki")
GROUPS = [("Start here", ["Home", "Getting-Started", "Using-the-Page"]),
          ("How it works", ["Scoring-and-Status", "Weighted-Rankings", "Chapter-Rosters", "Excel-Reports"]),
          ("Reference", ["Privacy", "Troubleshooting-and-Known-Limits", "For-Maintainers", "Version-History"])]
slug = lambda t: re.sub(r"[^a-z0-9]+", "-", t.lower()).strip("-")
PAGES = [p for _, ps in GROUPS for p in ps]
SLUGS = {slug(p) for p in PAGES}

def inline(t):
    codes = []
    def keep(m): codes.append("<code>%s</code>" % html.escape(m[1])); return "\0%d\0" % (len(codes) - 1)
    t = html.escape(re.sub(r"`([^`]+)`", keep, t), quote=False)
    def wiki(m):
        name, _, text = m[1].replace("\\|", "|").partition("|")
        if slug(name) not in SLUGS: raise SystemExit("Broken link: " + name)
        return '<a href="#%s">%s</a>' % (slug(name), text or name)
    t = re.sub(r"\[\[([^\]]+)\]\]", wiki, t)
    t = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r'<a href="\2" target="_blank" rel="noopener">\1</a>', t)
    t = re.sub(r'(?<!["\w>])(https?://[^\s<*]+)', r'<a href="\1" target="_blank" rel="noopener">\1</a>', t)
    t = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", t)
    return re.sub(r"\0(\d+)\0", lambda m: codes[int(m[1])], t)

def convert(md, page):
    out, L, i = [], md.strip().split("\n"), 0
    while i < len(L):
        s = L[i]
        if not s.strip(): i += 1
        elif s.startswith("```"):
            j = i + 1
            while not L[j].startswith("```"): j += 1
            out.append("<pre><code>%s</code></pre>" % html.escape("\n".join(L[i+1:j]))); i = j + 1
        elif s.startswith("#"):
            n = len(s) - len(s.lstrip("#")); t = s[n:].strip()
            out.append('<h%d id="%s">%s</h%d>' % (n, page if n == 1 else page + "--" + slug(t), inline(t), n)); i += 1
        elif s.startswith("|"):
            rows = []
            while i < len(L) and L[i].startswith("|"):
                rows.append([c.strip() for c in re.split(r"(?<!\\)\|", L[i])[1:-1]]); i += 1
            cell = lambda tag, r: "<tr>%s</tr>" % "".join("<%s>%s</%s>" % (tag, inline(c), tag) for c in r)
            out.append('<div class="tw"><table><thead>%s</thead><tbody>%s</tbody></table></div>' % (cell("th", rows[0]), "".join(cell("td", r) for r in rows[2:])))
        elif re.match(r"(- |\d+\. )", s):
            tag, first = ("ul", 1) if s.startswith("- ") else ("ol", int(s.split(".")[0])); items = []
            while i < len(L) and re.match(r"(- |\d+\. )", L[i]):
                items.append("<li>%s</li>" % inline(re.sub(r"^(- |\d+\. )", "", L[i]))); i += 1
            out.append("<%s%s>%s</%s>" % (tag, ' start="%d"' % first if first > 1 else "", "".join(items), tag))
        else:
            p = []
            while i < len(L) and L[i].strip() and not re.match(r"(#|\||```|- |\d+\. )", L[i]): p.append(L[i]); i += 1
            out.append("<p>%s</p>" % inline("\n".join(p)).replace("\n", "<br>"))
    return "\n".join(out)

title = lambda p: "Overview" if p == "Home" else p.replace("-", " ")
nav = "".join("<h2>%s</h2><ul>%s</ul>" % (g, "".join('<li><a href="#%s">%s</a></li>' % (slug(p), title(p)) for p in ps)) for g, ps in GROUPS)
arts = []
for n, p in enumerate(PAGES):
    with open(os.path.join(SRC, p + ".md"), encoding="utf-8") as f: body = convert(f.read(), slug(p))
    link = lambda q, d, a: '<a href="#%s"><span>%s</span>%s</a>' % (slug(q), d, title(q))
    pager = (link(PAGES[n-1], "Previous", "") if n else "<i></i>") + (link(PAGES[n+1], "Next", "") if n + 1 < len(PAGES) else "<i></i>")
    arts.append('<article data-page="%s" data-title="%s">\n%s\n<nav class="pager" aria-label="More articles">%s</nav></article>' % (slug(p), title(p), body, pager))
with open(os.path.join(BASE, "Scripts", "help_template.html"), encoding="utf-8") as f: tpl = f.read()
with open(os.path.join(BASE, "help.html"), "w", encoding="utf-8") as f:
    f.write(tpl.replace("<!--NAV-->", nav).replace("<!--ARTICLES-->", "\n".join(arts)))
print("Wrote help.html with", len(PAGES), "articles")
