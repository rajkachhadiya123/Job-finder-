"""Canada job mailer: finds new business analyst, GTM engineer and AI growth jobs in Canada
and emails them to you with an up-to-date Excel file attached.

  python mailer.py            one check, always followed by an email
  python mailer.py --dry-run  one check, writes the Excel file, sends and saves nothing
"""
import argparse, concurrent.futures as cf, datetime as dt, email.utils, hashlib, html, json, os, re, smtplib, ssl, sys, time
import urllib.error, urllib.parse, urllib.request
from email.message import EmailMessage
from pathlib import Path

HERE = Path(__file__).resolve().parent
STATE, SEED, XLSX = HERE / "state.json", HERE / "seed.json", HERE / "Canada_Jobs.xlsx"
SKIP_SENIOR = True  # leave out senior, lead, manager and director jobs
RAW = "https://raw.githubusercontent.com/"
LISTS = {  # community lists, each refreshed by its owner through the day
    "list:simplify-intern": (RAW + "SimplifyJobs/Summer2027-Internships/dev/.github/scripts/listings.json", "coop"),
    "list:simplify-newgrad": (RAW + "SimplifyJobs/New-Grad-Positions/dev/.github/scripts/listings.json", "junior"),
    "list:coawp": (RAW + "coawp-com/Canadian-Tech-Internships-2027/main/listings.json", "coop"),
    "list:canada-tracker": (RAW + "fxtiion-sys/canada-tech-internships/main/listings.json", "coop"),
    "list:negarprh": (RAW + "negarprh/Canadian-Tech-Internships-2027/main/README.md", "coop"),
}

# ---------------------------------------------------------------- filters
PROV = r"(?:ON|BC|QC|AB|NS|NB|MB|SK|NL|PE|PEI|YT|NT|NU)"
CANADA = re.compile(
    r"\bcanada\b|\bcanadian\b|,\s*" + PROV + r"\b|\b(?:ontario|qu[eé]bec|british columbia|alberta|nova scotia|"
    r"new brunswick|manitoba|saskatchewan|newfoundland|prince edward island|toronto|montr[eé]al|vancouver|ottawa|"
    r"calgary|edmonton|waterloo|kitchener|halifax|winnipeg|mississauga|markham|burnaby|kanata|fredericton|moncton|"
    r"saskatoon|regina|brampton|kelowna)\b", re.I)
NOT_CANADA = re.compile(r"ontario,\s*(?:ca\b(?!nada)|calif)|vancouver,\s*wa|waterloo,\s*(?:ia|iowa|belg|ny)|"
                        r"ottawa,\s*(?:il|ks|oh)|calgary,\s*tx", re.I)
STUDENT = re.compile(r"\bco-?\s?op\b|\bintern(?:ship)?s?\b|\bstudents?\b|\bstagiaires?\b|^stage\b|\bsummer analyst\b|\btrainee\b", re.I)
JUNIOR = re.compile(r"\bnew ?-?grad(?:uate)?s?\b|\bjunior\b|\bjr\b|\bentry[- ]level\b|\bearly[- ]career\b|\bassociate\b", re.I)
SENIOR = re.compile(r"\b(?:senior|sr|staff|principal|director|head|vp|vice president|lead|manager|chief)\b", re.I)
ROLES = [
    ("GTM engineer", re.compile(r"\bgtm\b|go[- ]to[- ]market|\brevops\b|revenue op|(?:sales|marketing) (?:op(?:s|erations)|engineer(?:ing)? automation|systems|technolog)|marketing automation", re.I)),
    ("AI and growth", re.compile(r"growth (?:engineer|market|analy|hack|associate|specialist|product|operations|intern|co-?op|student|developer)|(?:product|delivery) and growth|"
                                 r"\bai\b.{0,25}(?:automation|adoption|transformation|enablement|growth|operations|workflow|strateg)|automation (?:specialist|analyst|engineer.{0,20}\bai\b)|sales enablement", re.I)),
    ("Business analyst", re.compile(r"business (?:\w+ ){0,2}analy|business intelligence|\bbi analyst|(?:technical |it )?systems analyst|product analyst|(?:revenue|sales|marketing|growth) analyst|analyste d.affaires", re.I)),
]


# Close cousins of the three main titles, shown as "Related".
RELATED = [
    ("GTM engineer", re.compile(r"(?:forward[- ]deployed|solutions?|sales|pre-?sales|customer|marketing|partner(?:ship)?s?) engineer|solutions? (?:consultant|analyst|architect)|"
                                r"\bcrm\b|salesforce (?:admin|analyst|develop|consult)|hubspot|implementation (?:specialist|consultant|analyst|engineer)|"
                                r"customer success (?:engineer|operations|analyst)|(?:commercial|deal|partner|customer) operations|deal desk", re.I)),
    ("AI and growth", re.compile(r"\bai (?:product|solutions?|consult|analyst|specialist|agent|engineer|developer|deployment|program|marketing|implementation|champion|integration)|"
                                 r"\b(?:genai|generative ai|agentic|prompt engineer)|artificial intelligence|automation (?:engineer|developer|consultant)|\brpa\b|"
                                 r"demand gen|lifecycle market|performance market|digital market|marketing (?:data|analytics|scien)|product market|\bseo\b|growth\b(?!.*(?:cell|plant|crystal|crop))", re.I)),
    ("Business analyst", re.compile(r"(?:data|operations|operational|process|functional|requirements|reporting|insights?|project|program|strategy|digital|technology|technical|it|crm|erp|sap|quality|risk|"
                                    r"customer|commercial|pricing|performance|planning|financial systems|information|applications?|implementation|support|workforce) analyst|"
                                    r"analytics (?:analyst|associate|specialist|consultant|engineer|intern|co-?op|student)|(?:bi|power bi|tableau) (?:developer|specialist|consultant)|"
                                    r"business (?:process|operations|systems|transformation|technology|strategy|insights)|product (?:owner|operations)|strategy (?:and|&) operations|"
                                    r"digital transformation|process improvement|technology consult|analyste (?:fonctionnel|de donn|en intelligence)", re.I)),
]
# Titles that share a word with the list above but are a different kind of job.
OFF_TOPIC = re.compile(r"\b(?:civil|mechanical|electrical|chemical|structural|geotechnical|water|hvac|plc|scada|nurse|clinical|laborator|chemist|driver|cashier|retail|real estate|realtor|"
                       r"call cent|(?<!data )warehouse|(?:cell|plant|crystal|crop) growth|electrician|automotive|insurance (?:advis|agent)|industrial automation|control systems)", re.I)


def match_of(title):
    """(role type, Exact or Related) for a title we want, otherwise (None, None)."""
    title = title.replace("(", " ").replace(")", "").replace("  ", " ")
    title = re.sub(r"^(analyst|engineer|specialist|consultant), ([^,(-]+)", r"\2 \1", title, flags=re.I)  # "Analyst, marketing"
    for name, pat in ROLES:
        if pat.search(title):
            return name, "Exact"
    if not OFF_TOPIC.search(title):
        for name, pat in RELATED:
            if pat.search(title):
                return name, "Related"
    return None, None


def role_of(title):
    return match_of(title)[0]


# Job Bank (Government of Canada): searched by title, newest first, all provinces, all levels.
JOBBANK = "https://www.jobbank.gc.ca/jobsearch/jobsearch?searchstring={}&sort=D"
JOBBANK_TERMS = ["business analyst", "business systems analyst", "business intelligence analyst", "systems analyst", "data analyst", "marketing analyst",
                 "operations analyst", "information technology analyst", "revenue operations", "sales operations", "sales engineer", "CRM",
                 "digital marketing", "digital marketing analyst", "AI automation", "artificial intelligence", "automation specialist", "digital transformation"]


def in_canada(locs):
    return any(CANADA.search(x) and not NOT_CANADA.search(x) for x in locs if x)


def level_of(title):
    if STUDENT.search(title) and not re.search(r"student (?:success|recruit|affairs|services)|recruiter", title, re.I):
        return "Student"
    return "New grad / junior" if JUNIOR.search(title) else "Full-time"


def find_terms(text):
    out = []
    for s, y in re.findall(r"\b(winter|spring|summer|fall|autumn)\s*(?:term\s*)?(20\d\d)\b", text, re.I):
        out.append(f"{'Fall' if s.lower() == 'autumn' else s.title()} {y}")
    for y, s in re.findall(r"\b(20\d\d)\s+(winter|spring|summer|fall)\b", text, re.I):
        out.append(f"{s.title()} {y}")
    for m, y in re.findall(r"\b(january|may|september)\s+(20\d\d)\b", text, re.I):
        out.append({"january": "Winter", "may": "Summer", "september": "Fall"}[m.lower()] + " " + y)
    return list(dict.fromkeys(out))


# ---------------------------------------------------------------- fetching
def fetch(url, etag=None, tries=2, timeout=40):
    """Returns (status, text, etag). Status 304 means nothing changed since last time."""
    headers = {"User-Agent": "canada-job-mailer (personal job search)", "Accept": "application/json, text/plain, */*"}
    if etag:
        headers["If-None-Match"] = etag
    for attempt in range(1, tries + 1):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=headers), timeout=timeout) as r:
                return r.status, r.read().decode("utf-8", "replace"), r.headers.get("ETag")
        except urllib.error.HTTPError as e:
            if e.code in (304, 404) or attempt == tries:
                return e.code, "", etag
        except Exception as e:
            if attempt == tries:
                return 0, str(e), etag
        time.sleep(1.5)


def job(company, title, locs, url, posted, level, terms=()):
    title = re.sub(r"\s+", " ", title or "").strip()
    terms = [t for t in terms if re.search(r"20\d\d", t)] or find_terms(title)
    return {"company": (company or "").strip(), "title": title, "location": " / ".join(dict.fromkeys(l for l in locs if l))[:120],
            "url": url or "", "posted": posted or "", "level": level, "term": ", ".join(terms), "about": ""}


def excerpt(text, size=450):
    """The part of a posting about the work itself, shortened."""
    text = html.unescape(re.sub(r"<[^>]+>", " ", html.unescape(text)))
    text = re.sub(r"\s+", " ", text).strip()
    m = re.search(r"(?:what you.?ll (?:do|be doing|own)|what you will do|responsibilities|your role|the role|in this role|about the (?:job|position))\b", text, re.I)
    text = text[m.start():] if m else text
    return text if len(text) <= size else text[:size].rsplit(" ", 1)[0] + "..."


def day(epoch):
    return dt.datetime.fromtimestamp(epoch, dt.timezone.utc).strftime("%Y-%m-%d") if epoch else ""


def pretty(slug):
    return re.sub(r"[-_.]+", " ", urllib.parse.unquote(slug)).strip().title()


def parse_simplify(text, level):
    out = []
    for x in json.loads(text):
        if x.get("active") and x.get("is_visible", True):
            locs = x.get("locations") or []
            if in_canada(locs):
                out.append(job(x["company_name"], x["title"], [l for l in locs if in_canada([l])], x["url"],
                               day(x.get("date_posted")), level, x.get("terms") or ()))
    return out


def parse_coawp(text, level):
    return [job(x["company"], x["title"], x.get("locations") or ["Canada"], x["apply_url"], x.get("posted"), level,
                x.get("terms") or ()) for x in json.loads(text)]


def parse_tracker(text, level):
    return [job(x["company"], x["role"], [x.get("location")], x["url"], x.get("date_posted"), level,
                [x.get("term") or ""]) for x in json.loads(text) if x.get("status") == "open"]


def parse_negarprh(text, level):
    out, company = [], ""
    text = text.split("BEGIN:INTERNSHIPS_TABLE", 1)[-1].split("END:INTERNSHIPS_TABLE", 1)[0]
    for line in text.splitlines():
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cells) < 5 or cells[0] in ("Company", "") or set(cells[0]) <= set("-: "):
            continue
        if "↳" not in cells[0]:
            company = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", cells[0]).strip("* ")
        link = re.search(r".*\]\((https?://[^\s]+)\)\s*$", cells[3])
        if link:
            try:
                posted = dt.datetime.strptime(cells[4], "%b %d, %Y").strftime("%Y-%m-%d")
            except ValueError:
                posted = ""
            out.append(job(company, cells[1], [cells[2]], link[1], posted, level))
    return out


def parse_jobbank(text):
    out = []
    for block in re.findall(r"<article\b.*?</article>", text, re.S):
        def part(cls):
            m = re.search(rf'class="{cls}"[^>]*>(.*?)</(?:li|h3)>', block, re.S)
            t = re.sub(r'<span class="(?:wb-inv|description)".*?</span>', " ", m[1], flags=re.S) if m else ""
            return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", t))).strip()
        num, title = re.search(r"jobposting/(\d+)", block), part("noctitle")
        if not num or not title:
            continue
        try:
            posted = dt.datetime.strptime(part("date"), "%B %d, %Y").strftime("%Y-%m-%d")
        except ValueError:
            posted = ""
        title = title[:1].upper() + title[1:]
        j = job(part("business"), title, [part("location")], f"https://www.jobbank.gc.ca/jobsearch/jobposting/{num[1]}", posted, level_of(title))
        j["pay"] = re.sub(r"^Salary:?\s*", "", part("salary"))[:60]
        out.append(j)
    return out


def read_jobbank():
    """One slow request at a time: the site asks for 5 seconds between requests."""
    found, answered, failed, start = {}, 0, 0, time.time()
    for i, term in enumerate(JOBBANK_TERMS):
        if failed >= 3 or time.time() - start > 300:  # a slow day at Job Bank must never hold up the email
            print("  Job Bank is slow, skipping the rest until the next check")
            break
        if i:
            time.sleep(5)
        code, text, _ = fetch(JOBBANK.format(urllib.parse.quote_plus(term)), tries=1, timeout=25)
        print(f"  {term}: {code}, {text.count('<article')} results")
        if code == 200 and "jobsearch" in text:
            answered += 1
            failed = 0
            for j in parse_jobbank(text):
                found[j["url"]] = j
        else:
            failed += 1
    print(f"Job Bank: {answered}/{len(JOBBANK_TERMS)} searches answered, {len(found)} postings read")
    blank = {f: sum(not j[f] for j in found.values()) for f in ("company", "location", "posted", "pay")}
    print("  missing details:", blank)
    print("  matching titles:", sorted({j["title"] for j in found.values() if role_of(j["title"])}))
    return (list(found.values()) if answered else None), answered


def parse_greenhouse(text, slug):
    for x in json.loads(text)["jobs"]:
        loc = (x.get("location") or {}).get("name") or ""
        yield job(x.get("company_name") or pretty(slug), x["title"], [loc], x["absolute_url"],
                  (x.get("first_published") or "")[:10], None), in_canada([loc])


def parse_lever(text, slug):
    for x in json.loads(text):
        c = x.get("categories") or {}
        locs = c.get("allLocations") or [c.get("location") or ""]
        j = job(pretty(slug), x["text"], locs, x["hostedUrl"], day((x.get("createdAt") or 0) / 1000), None)
        parts = [x.get("descriptionPlain") or ""] + [f"{p.get('text', '')}: {p.get('content', '')}" for p in x.get("lists") or []]
        j["about"] = excerpt("\n".join(parts))
        yield j, x.get("country") == "CA" or in_canada(locs)


def parse_ashby(text, slug):
    for x in json.loads(text)["jobs"]:
        if x.get("isListed") is False:
            continue
        places = [x] + (x.get("secondaryLocations") or [])
        locs = []
        for p in places:
            country = ((p.get("address") or {}).get("postalAddress") or {}).get("addressCountry") or ""
            name = p.get("location") or ""
            if country.lower() in ("canada", "ca") or in_canada([name]):
                locs.append(name)
        j = job(pretty(slug), x["title"], locs, x["jobUrl"], (x.get("publishedAt") or "")[:10], None)
        j["about"] = excerpt(x.get("descriptionPlain") or "")
        yield j, bool(locs)


BOARDS = {
    "greenhouse": ("https://boards-api.greenhouse.io/v1/boards/{}/jobs", parse_greenhouse),
    "lever": ("https://api.lever.co/v0/postings/{}?mode=json", parse_lever),
    "ashby": ("https://api.ashbyhq.com/posting-api/job-board/{}", parse_ashby),
}
LIST_PARSERS = {"list:coawp": parse_coawp, "list:canada-tracker": parse_tracker, "list:negarprh": parse_negarprh}
BOARD_URLS = {
    "greenhouse": r"greenhouse\.io/(?:embed/job_app\?(?:[^#\s]*&)?for=)?([A-Za-z0-9_-]+)",
    "lever": r"jobs\.lever\.co/([A-Za-z0-9_.-]+)",
    "ashby": r"jobs\.ashbyhq\.com/([^/?#\s]+)",
}


def discover_boards(url):
    """Any employer seen hiring in Canada on one of these systems gets watched directly from then on."""
    for ats, pat in BOARD_URLS.items():
        m = re.search(pat, url)
        if m and m[1] not in ("embed", "v1") and not re.fullmatch(r"[0-9a-f-]{36}", m[1]):
            return f"{ats}:{m[1]}"


def discover_from_list(text):
    found = set()
    cutoff = time.time() - 400 * 86400
    for x in json.loads(text):
        if (x.get("date_posted") or 0) > cutoff and in_canada(x.get("locations") or []):
            b = discover_boards(x.get("url") or "")
            if b:
                found.add(b)
    return found


# ---------------------------------------------------------------- matching the same job across sources
def key_of(url):
    p = urllib.parse.urlsplit(url)
    q = urllib.parse.parse_qs(p.query)
    gh = q.get("gh_jid") or q.get("token") or re.findall(r"greenhouse\.io/.*/jobs/(\d+)", url)
    if gh:
        return "gh:" + gh[0]
    m = re.search(r"(?:lever\.co|ashbyhq\.com)/.*?([0-9a-f]{8}-[0-9a-f-]{27})", url)
    if m:
        return "id:" + m[1]
    m = re.search(r"smartrecruiters\.com/.*?(\d{9,})", url)
    if m:
        return "sr:" + m[1]
    m = re.search(r"([\w-]+)\.wd\d+\.myworkday(?:jobs|site)\.com/.*_([A-Za-z]*-?\d[\w-]*?)(?:-\d{1,2})?(?:/|$)", p.scheme + "://" + p.netloc + p.path)
    if m:
        return f"wd:{m[1]}:{m[2]}".lower()
    keep = "&".join(f"{k}={v[0]}" for k, v in sorted(q.items()) if not re.match(r"utm_|ref|source|src|gh_src|lang", k))
    return hashlib.sha1(f"{p.netloc.removeprefix('www.')}{p.path.rstrip('/')}?{keep}".lower().encode()).hexdigest()[:16]


def twin_of(j):
    norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower())
    city = norm(re.split(r"[,/]", j["location"] or "")[0])
    return f"{norm(j['company'])[:12]}|{norm(j['title'])}|{city}"



def load(path, default):
    return json.loads(path.read_text("utf-8")) if path.exists() else default


# ---------------------------------------------------------------- Excel file
def safe(v):
    v = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(v or ""))
    return v


def build_xlsx(jobs, new_keys):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook(); ws = wb.active; ws.title = "Jobs"
    cols = [("Posted", 12), ("New", 7), ("Job title", 40), ("Company", 22), ("Role type", 17), ("Match", 10), ("Level", 16), ("Location", 26),
            ("Term", 16), ("Deadline", 12), ("Pay (CAD)", 18), ("About the job", 70), ("Apply", 9)]
    ws.append([c for c, _ in cols])
    for i, (_, w) in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
        c = ws.cell(1, i); c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F3864")
    for r, (k, j) in enumerate(jobs, 2):
        def d(s):
            return dt.date.fromisoformat(s) if re.fullmatch(r"\d{4}-\d\d-\d\d", s or "") else safe(s) or "Not shown"
        vals = [d(j["posted"]), "New" if k in new_keys else "", safe(j["title"]), safe(j["company"]), j["role"], j.get("match", "Exact"), j["level"], safe(j["location"]),
                safe(j["term"]) or "Not shown", d(j.get("deadline")), safe(j.get("pay")) or "Not shown",
                safe(j["about"]) or "Open the link for details.", "Apply"]
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v); c.font = Font(name="Arial", size=10); c.alignment = Alignment(vertical="top", wrap_text=True)
            if isinstance(v, str):
                c.data_type = "s"  # text from a posting is never treated as a formula
            else:
                c.number_format = "yyyy-mm-dd"
            if k in new_keys:
                c.fill = PatternFill("solid", fgColor="E2EFDA")
        if j["url"].startswith("http"):
            c.hyperlink = j["url"]; c.font = Font(name="Arial", size=10, color="0563C1", underline="single")
    ws.freeze_panes = "D2"; ws.auto_filter.ref = ws.dimensions
    wb.save(XLSX)


# ---------------------------------------------------------------- email
def send_mail(jobs, new_keys, first_run, warning, hours):
    user, password = os.environ.get("MAIL_USER", "").strip(), os.environ.get("MAIL_APP_PASSWORD", "").replace(" ", "").strip()
    to = os.environ.get("MAIL_TO", "").strip() or user
    if not user or not password:
        sys.exit("MAIL_USER or MAIL_APP_PASSWORD is missing. Add both under Settings > Secrets and variables > Actions.")
    new = sorted((j for k, j in jobs if k in new_keys), key=lambda j: j.get("match") == "Related")  # exact titles first
    n = f"{len(new)} new job{'' if len(new) == 1 else 's'}"
    msg = EmailMessage()
    if first_run:
        subject = f"Your job alerts are on: {len(jobs)} open jobs in Canada"
        intro = ("Your job alerts work. The attached Excel file has every open job found so far, newest first. "
                 "From now on you get an email about every 2 hours, whether or not there is something new.")
    elif new:
        subject = f"{n} in Canada: " + ", ".join(dict.fromkeys(re.sub(r"\s+", " ", j["company"] or "employer not named") for j in new[:3]))
        intro = f"{n} found. The attached Excel file has all {len(jobs)} open jobs, with new ones in green."
    else:
        subject = f"No new job postings in the last {hours} hours"
        intro = f"There are no new job postings since the last check, about {hours} hours ago. The attached Excel file has the {len(jobs)} jobs that are still open."
    if warning:
        intro += " " + warning
    msg["Subject"] = subject
    msg["From"], msg["To"] = user, to
    show = [] if first_run else new[:40]
    text, rows = [intro, ""], []
    for j in show:
        info = " | ".join(v for v in (j.get("match") == "Related" and "Related title", j["location"], j["level"], j["term"], f"posted {j['posted']}" if j["posted"] else "", j.get("pay")) if v)
        text += [f"{j['title']} - {j['company']}", info, j["about"], "Apply: " + j["url"], ""]
        e = html.escape
        rows.append(f'<p style="margin:0 0 18px"><b>{e(j["title"])}</b>, {e(j["company"])}<br>{e(info)}<br>{e(j["about"])}'
                    f'{"<br>" if j["about"] else ""}<a href="{e(j["url"], quote=True)}">Apply</a></p>')
    if len(new) > len(show) and not first_run:
        more = f"{len(new) - len(show)} more are in the Excel file."
        text.append(more); rows.append(f"<p>{more}</p>")
    msg.set_content("\n".join(text))
    msg.add_alternative(f'<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.45"><p>{html.escape(intro)}</p>{"".join(rows)}</div>', subtype="html")
    msg.add_attachment(XLSX.read_bytes(), maintype="application", filename="Canada_Jobs.xlsx",
                       subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    host, port = os.environ.get("SMTP_HOST") or "smtp.gmail.com", int(os.environ.get("SMTP_PORT") or 465)
    with smtplib.SMTP_SSL(host, port, context=ssl.create_default_context(), timeout=60) as s:
        s.login(user, password)
        s.send_message(msg)
    print("Email sent.")


# ---------------------------------------------------------------- one check
def run(dry=False):
    now = time.time()
    first_run = not STATE.exists()
    state = load(STATE, {"jobs": {}, "boards": [], "missing": {}, "sources": []})
    jobs = state["jobs"]
    if first_run:
        for s in load(SEED, []):
            jobs[key_of(s["url"])] = {**s, "found": int(now), "in": ["seed"], "mailed": True}
    results, status, boards = {}, {}, set(state["boards"])

    def read(name):
        if name in LISTS:
            url, level = LISTS[name]
            code, text, _ = fetch(url)
            if code != 200:
                return code, None, set()
            out = LIST_PARSERS.get(name, parse_simplify)(text, level)
            if name == "list:simplify-newgrad":
                for j in out:
                    j["level"] = "New grad / junior"
            else:
                for j in out:
                    j["level"] = "Student"
            return code, out, discover_from_list(text) if "simplify" in name else set()
        ats, slug = name.split(":", 1)
        code, text, _ = fetch(BOARDS[ats][0].format(slug))
        if code != 200:
            return code, None, set()
        out = []
        for j, canada in BOARDS[ats][1](text, slug):
            if canada and role_of(j["title"]):
                j["level"] = level_of(j["title"])
                out.append(j)
        return code, out, set()

    def gather(names):
        with cf.ThreadPoolExecutor(12) as ex:
            futures = {ex.submit(read, n): n for n in names}
            for fu in cf.as_completed(futures):
                n = futures[fu]
                try:
                    status[n], out, found = fu.result()
                except Exception as e:  # one broken source never stops the others
                    status[n] = type(e).__name__
                    continue
                if out is not None:
                    results[n] = out
                    boards.update(found, {b for b in (discover_boards(j["url"]) for j in out) if b})

    boards |= {b for b in (discover_boards(j["url"]) for j in jobs.values()) if b}
    gather(LISTS)
    bank, answered = read_jobbank()
    status["jobbank"] = 200 if answered else "no answer"
    if bank is not None:
        results["jobbank"] = bank
    gather(sorted(b for b in boards if state["missing"].get(b, 0) < now - 86400))
    ok = [n for n, c in status.items() if c == 200]
    print(f"{len(ok)}/{len(status)} sources answered")
    bad = [f"{n} ({c})" for n, c in sorted(status.items()) if c != 200]
    if bad:
        print("  not answering:", ", ".join(bad[:40]))
    if not ok:
        sys.exit("No source could be reached, so nothing was changed.")

    twins = {twin_of(j): k for k, j in jobs.items() if not j.get("closed")}
    for name in sorted(results, key=lambda n: n.startswith("list:")):  # employer pages first
        new_source, present = name not in state["sources"], set()
        for j in results[name]:
            role, match = match_of(j["title"])
            if not role or not j["url"].startswith("http") or (SKIP_SENIOR and j["level"] != "Student" and SENIOR.search(j["title"])):
                continue
            k = key_of(j["url"])
            if k not in jobs:
                k = twins.get(twin_of(j), k)
            present.add(k)
            old = jobs.get(k)
            if old and (not old.get("closed") or old["closed"] > now - 3 * 86400):
                old.pop("closed", None)
                if name not in old["in"]:
                    old["in"].append(name)
                for f in ("about", "term", "posted", "pay"):
                    old[f] = old.get(f) or j.get(f, "")
                continue
            stale = j["posted"] and j["posted"] < day(now - 3 * 86400)  # an old job on a page we just started reading
            jobs[k] = {**j, "role": role, "match": match, "found": int(now), "in": [name], "mailed": bool(first_run or (new_source and stale))}
            twins[twin_of(j)] = k
        if name == "jobbank":  # its search only shows the newest jobs, so a missing job is not a closed one
            continue
        had = [k for k, j in jobs.items() if name in j["in"] and not j.get("closed")]
        if results[name] or len(had) <= 5:  # a sudden empty reply is treated as a glitch
            for k in had:
                if k not in present:
                    jobs[k]["in"].remove(name)
                    if not jobs[k]["in"]:
                        jobs[k]["closed"] = int(now)
    today = day(now)
    for j in jobs.values():
        if not j.get("closed") and ((re.match(r"20\d\d-", j.get("deadline") or "") and j["deadline"] < today)
                                    or (j["in"] == ["seed"] and j["found"] < now - 60 * 86400)
                                    or (j["in"] == ["jobbank"] and (j["posted"] or day(j["found"])) < day(now - 30 * 86400))):
            j["closed"] = int(now)
    for k in [k for k, j in jobs.items() if j.get("closed", now) < now - 180 * 86400]:
        del jobs[k]
    state["boards"] = sorted(boards)
    state["sources"] = sorted(set(state["sources"]) | set(results))
    state["missing"] = {**{b: t for b, t in state["missing"].items() if status.get(b) != 200}, **{b: int(now) for b, c in status.items() if c == 404}}

    live = sorted(((k, j) for k, j in jobs.items() if not j.get("closed")), key=lambda x: (x[1]["posted"] or day(x[1]["found"]), x[1]["found"]), reverse=True)
    new_keys = {k for k, j in live if not j.get("mailed")}
    for k in new_keys:  # Greenhouse sends descriptions one job at a time
        j = jobs[k]
        b = next((b for b in j["in"] if b.startswith("greenhouse:")), None)
        if b and not j["about"] and k.startswith("gh:"):
            code, text, _ = fetch(f"https://boards-api.greenhouse.io/v1/boards/{b[11:]}/jobs/{k[3:]}")
            if code == 200:
                j["about"] = excerpt(json.loads(text).get("content") or "")
    print(f"{len(live)} open jobs, {len(new_keys)} new")
    for k in new_keys:
        print("  NEW", jobs[k]["company"], "|", jobs[k]["title"], "|", jobs[k]["location"])
    build_xlsx(live, new_keys)
    if dry:
        return live, new_keys
    down = [n for n in [*LISTS, "jobbank"] if status.get(n) != 200]
    boards_down = sum(c not in (200, 404) for n, c in status.items() if ":" in n and n not in LISTS)
    warning = ""
    if down or boards_down > 20:
        warning = f"Note: {len(down) + boards_down} job sources did not answer this time, so something could be missing. They are tried again at the next check."
    send_mail(live, new_keys, first_run, warning, max(1, round((now - state.get("last_run", now - 7200)) / 3600)))  # if this fails nothing is saved, so the next run tries again
    for j in jobs.values():
        j["mailed"] = True
    state["last_run"] = int(now)
    tmp = STATE.with_suffix(".tmp")
    tmp.write_text(json.dumps(state, ensure_ascii=False, indent=0, sort_keys=True), "utf-8")
    tmp.replace(STATE)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true")
    run(ap.parse_args().dry_run)
