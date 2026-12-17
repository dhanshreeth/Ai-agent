#!/usr/bin/env python3
"""
Hospital Digital Presence Audit Agent  (25-field audit -> Excel)

How it works
  1. Deterministic website scan (HTTPS, meta tags, schema, robots.txt, sitemap, llms.txt,
     broken links, PageSpeed API...) -> hard facts for fields 1-14.
  2. Claude + web search researches Google Maps, reviews, social, WhatsApp, competitors.
  3. AI-platform probe (Claude always; ChatGPT/Gemini/Perplexity if API keys are set).
  4. Claude synthesises everything into the 25 fields + competitors + opportunities (JSON).
  5. openpyxl writes a formatted .xlsx workbook.

Usage
  export ANTHROPIC_API_KEY=sk-ant-...
  python hospital_audit_agent.py --name "Sunrise Hospital" --city "Pune" \
      --website https://sunrisehospital.example --speciality "cardiology"

Optional env vars: PAGESPEED_API_KEY, OPENAI_API_KEY, GEMINI_API_KEY, PERPLEXITY_API_KEY,
                   CLAUDE_MODEL, OPENAI_MODEL, GEMINI_MODEL, PERPLEXITY_MODEL
"""
import argparse
import datetime as dt
import json
import os
import re
import sys
from collections import deque
from urllib import robotparser
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

CLAUDE_MODEL = os.getenv("CLAUDE_MODEL", "claude-sonnet-5-5")
UA = {"User-Agent": "Mozilla/5.0 (compatible; HospitalAuditBot/1.0)"}

# --------------------------------------------------------------------------------------
# The 25 audit fields
# --------------------------------------------------------------------------------------
FIELDS = [
    (1, "Website", "Website availability", "Website exists, URL, HTTPS and accessibility"),
    (2, "Website", "Essential information", "Hospital name, address, contact, timings and emergency details"),
    (3, "Website", "Services and specialities", "Departments, treatments, facilities and diagnostic services"),
    (4, "Website", "Doctor profiles", "Qualifications, specialities, experience and registration details"),
    (5, "Website", "Patient facilities", "Appointment booking, enquiry forms, insurance and patient FAQs"),
    (6, "Website", "Mobile friendliness", "Responsive design, navigation and readability"),
    (7, "Website", "Website performance", "Loading speed, PageSpeed and Core Web Vitals"),
    (8, "Website", "Privacy and compliance", "Privacy policy, patient data protection, consent, NMC and DPDP checks"),
    (9, "SEO", "On-page SEO", "Meta titles, descriptions, headings, keywords and image alt text"),
    (10, "SEO", "Local SEO", "Location-based keywords, hospital address and local search visibility"),
    (11, "SEO", "Technical SEO", "XML sitemap, robots.txt, indexing, broken links and canonical tags"),
    (12, "SEO / AEO", "Structured data", "Hospital, doctor, speciality and relevant FAQ schema"),
    (13, "AEO / GEO", "AI-readable content", "FAQs, clear answers, factual content and structured information"),
    (14, "AEO / GEO", "AI crawler accessibility", "Access for relevant search crawlers and optional llms.txt"),
    (15, "Google Maps", "Google Business Profile", "Profile existence, verification, category, address and contact"),
    (16, "Google Maps", "Reviews and reputation", "Rating, review count, recent reviews and responses"),
    (17, "Google Maps", "Maps visibility", "Ranking for hospital and speciality searches in target locations"),
    (18, "Social Media", "Instagram and Facebook", "Account existence, followers, activity and engagement"),
    (19, "Social Media", "Social content quality", "Doctor introductions, educational content and hospital updates"),
    (20, "WhatsApp", "WhatsApp Business", "Account availability, click-to-chat and business profile"),
    (21, "WhatsApp", "Patient communication", "Enquiries, appointment assistance and response time"),
    (22, "AI Search", "ChatGPT visibility", "Hospital discoverability and accuracy of answers"),
    (23, "AI Search", "Claude, Gemini and Perplexity", "Hospital discoverability and accuracy across AI platforms"),
    (24, "Competitor", "Competitor benchmarking", "Compare 3-5 nearby hospitals across all major digital channels"),
    (25, "Opportunity", "Digital gaps and opportunities", "Missing features, weaknesses and potential Nevic Labs solutions"),
]
CATEGORIES = ["Website", "SEO", "SEO / AEO", "AEO / GEO", "Google Maps", "Social Media",
              "WhatsApp", "AI Search", "Competitor", "Opportunity"]


def log(msg):
    print(f"[audit] {msg}", file=sys.stderr, flush=True)


# --------------------------------------------------------------------------------------
# 1. Website scanner (hard facts)
# --------------------------------------------------------------------------------------
def fetch(url, timeout=20):
    try:
        return requests.get(url, headers=UA, timeout=timeout, allow_redirects=True)
    except requests.RequestException:
        return None


def normalise_url(url):
    url = url.strip()
    if not re.match(r"^https?://", url):
        url = "https://" + url
    return url.rstrip("/")


def jsonld_types(soup):
    types = set()
    for s in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(s.string or "")
        except (json.JSONDecodeError, TypeError):
            continue
        stack = [data]
        while stack:
            d = stack.pop()
            if isinstance(d, list):
                stack.extend(d)
            elif isinstance(d, dict):
                t = d.get("@type")
                if isinstance(t, list):
                    types.update(map(str, t))
                elif t:
                    types.add(str(t))
                stack.extend(v for v in d.values() if isinstance(v, (dict, list)))
    return sorted(types)


KEYWORDS = {
    "emergency": ["emergency", "casualty", "trauma"], "twentyfour_seven": ["24x7", "24/7", "24 x 7", "24 hours"],
    "ambulance": ["ambulance"], "appointment": ["appointment", "book a", "book now"],
    "insurance": ["insurance", "cashless", "tpa", "mediclaim"], "faq": ["faq", "frequently asked"],
    "privacy": ["privacy policy"], "consent": ["consent"], "dpdp": ["dpdp", "digital personal data"],
    "nabh": ["nabh"], "nabl": ["nabl"], "nmc_reg": ["nmc", "medical council", "reg. no", "registration no", "mmc"],
    "whatsapp": ["whatsapp", "wa.me"], "timings": ["opd timing", "visiting hours", "opd hours", "working hours", "timings"],
}
PAGE_HINTS = {"doctors": ["doctor", "consultant", "physician"], "services": ["department", "speciality",
              "specialty", "service", "treatment"], "contact": ["contact"], "about": ["about"],
              "privacy": ["privacy"], "appointment": ["appointment", "book"], "faq": ["faq"]}


def page_facts(url, resp):
    soup = BeautifulSoup(resp.text, "html.parser")
    schema = jsonld_types(soup)
    for t in soup(["script", "style", "noscript"]):
        t.decompose()
    imgs = soup.find_all("img")
    text = re.sub(r"\s+", " ", soup.get_text(" ")).strip()
    low = text.lower()
    meta_desc = soup.find("meta", attrs={"name": "description"})
    canon = soup.find("link", rel="canonical")
    viewport = soup.find("meta", attrs={"name": "viewport"})
    return soup, {
        "url": url, "title": (soup.title.string or "").strip() if soup.title else "",
        "meta_description": (meta_desc.get("content", "") if meta_desc else ""),
        "h1": [h.get_text(" ", strip=True) for h in soup.find_all("h1")][:5],
        "h2_count": len(soup.find_all("h2")), "images": len(imgs),
        "images_missing_alt": sum(1 for i in imgs if not (i.get("alt") or "").strip()),
        "viewport_meta": bool(viewport), "canonical": canon.get("href") if canon else None,
        "html_lang": soup.html.get("lang") if soup.html else None,
        "schema_types": schema, "forms": len(soup.find_all("form")),
        "tel_links": [a["href"] for a in soup.select('a[href^="tel:"]')][:5],
        "mailto_links": [a["href"] for a in soup.select('a[href^="mailto:"]')][:3],
        "keyword_flags": {k: any(w in low for w in ws) for k, ws in KEYWORDS.items()},
        "text_excerpt": text[:1800],
    }


def pagespeed(url):
    key = os.getenv("PAGESPEED_API_KEY")
    out = {}
    for strategy in ("mobile", "desktop"):
        params = {"url": url, "strategy": strategy, "category": "performance"}
        if key:
            params["key"] = key
        try:
            r = requests.get("https://www.googleapis.com/pagespeedonline/v5/runPagespeed",
                             params=params, timeout=90)
            j = r.json()
            lh = j["lighthouseResult"]
            a = lh["audits"]
            out[strategy] = {
                "performance_score": round(lh["categories"]["performance"]["score"] * 100),
                "LCP": a["largest-contentful-paint"]["displayValue"],
                "CLS": a["cumulative-layout-shift"]["displayValue"],
                "TBT": a["total-blocking-time"]["displayValue"],
                "FCP": a["first-contentful-paint"]["displayValue"],
            }
        except Exception as e:  # noqa: BLE001
            out[strategy] = {"error": f"PageSpeed unavailable ({type(e).__name__}); try setting PAGESPEED_API_KEY"}
    return out


def scan_website(url):
    url = normalise_url(url)
    facts = {"input_url": url}
    r = fetch(url)
    if r is None:
        facts.update(reachable=False)
        return facts, ""
    facts.update(reachable=r.status_code < 400, status=r.status_code, final_url=r.url,
                 https=r.url.startswith("https://"), response_seconds=round(r.elapsed.total_seconds(), 2),
                 html_kb=round(len(r.content) / 1024))
    http_try = fetch(url.replace("https://", "http://", 1))
    facts["http_redirects_to_https"] = bool(http_try and http_try.url.startswith("https://"))

    base = r.url
    root = f"{urlparse(base).scheme}://{urlparse(base).netloc}"
    soup, home = page_facts(base, r)
    facts["homepage"] = home

    # internal links, social links, key inner pages
    internal, social = {}, set()
    for a in soup.find_all("a", href=True):
        href = urljoin(base, a["href"])
        host = urlparse(href).netloc
        if any(s in host for s in ("instagram.com", "facebook.com", "youtube.com", "linkedin.com",
                                   "twitter.com", "x.com", "wa.me", "whatsapp.com")):
            social.add(href)
        elif host == urlparse(base).netloc and not href.split("#")[0].endswith((".pdf", ".jpg", ".png", ".zip")):
            internal[href.split("#")[0]] = (a.get_text(" ", strip=True) or "").lower()
    facts["social_links_on_site"] = sorted(social)[:12]
    facts["nav_link_count"] = len(internal)

    chosen = {}
    for u, label in internal.items():
        for page, hints in PAGE_HINTS.items():
            if page not in chosen and any(h in (u.lower() + " " + label) for h in hints):
                chosen[page] = u
    inner, combined = {}, [home["text_excerpt"]]
    all_flags = dict(home["keyword_flags"])
    all_schema = set(home["schema_types"])
    for page, u in chosen.items():
        rr = fetch(u)
        if rr is not None and rr.status_code < 400:
            _, pf = page_facts(u, rr)
            inner[page] = {k: pf[k] for k in ("url", "title", "meta_description", "h1", "schema_types", "forms")}
            inner[page]["excerpt"] = pf["text_excerpt"][:600]
            combined.append(f"[{page}] {pf['text_excerpt'][:900]}")
            for k, v in pf["keyword_flags"].items():
                all_flags[k] = all_flags.get(k, False) or v
            all_schema.update(pf["schema_types"])
    facts["inner_pages_found"] = inner
    facts["pages_not_found"] = [p for p in PAGE_HINTS if p not in chosen]
    facts["keyword_flags_sitewide"] = all_flags
    facts["schema_types_sitewide"] = sorted(all_schema)

    # broken link sample
    broken, checked = [], 0
    for u in list(internal)[:25]:
        checked += 1
        try:
            s = requests.head(u, headers=UA, timeout=10, allow_redirects=True).status_code
            if s >= 400:
                broken.append({"url": u, "status": s})
        except requests.RequestException:
            broken.append({"url": u, "status": "error"})
    facts["broken_links"] = {"checked": checked, "broken": broken}

    # robots / sitemap / llms.txt / AI crawlers
    rb = fetch(root + "/robots.txt")
    robots_ok = bool(rb and rb.status_code == 200 and "user-agent" in rb.text.lower())
    facts["robots_txt"] = robots_ok
    sitemaps = re.findall(r"(?im)^sitemap:\s*(\S+)", rb.text) if robots_ok else []
    if not sitemaps:
        sm = fetch(root + "/sitemap.xml")
        if sm and sm.status_code == 200 and ("<urlset" in sm.text or "<sitemapindex" in sm.text):
            sitemaps = [root + "/sitemap.xml"]
    facts["sitemaps"] = sitemaps
    crawlers = ["Googlebot", "Bingbot", "GPTBot", "OAI-SearchBot", "ChatGPT-User", "ClaudeBot", "Claude-SearchBot",
                "PerplexityBot", "Google-Extended", "CCBot"]
    access = {}
    if robots_ok:
        rp = robotparser.RobotFileParser()
        rp.parse(rb.text.splitlines())
        access = {c: rp.can_fetch(c, root + "/") for c in crawlers}
    facts["crawler_access_per_robots_txt"] = access or "robots.txt missing (all crawlers allowed by default)"
    llms = fetch(root + "/llms.txt")
    facts["llms_txt"] = bool(llms and llms.status_code == 200 and len(llms.text) > 20 and "<html" not in llms.text[:200].lower())

    log("running PageSpeed (can take ~30-60s)...")
    facts["pagespeed"] = pagespeed(base)
    return facts, "\n".join(combined)[:7000]


# --------------------------------------------------------------------------------------
# 2. Claude + web search research
# --------------------------------------------------------------------------------------
def get_client():
    import anthropic
    return anthropic.Anthropic()


def claude_search(client, prompt, system, max_uses=8, max_tokens=4000):
    messages = [{"role": "user", "content": prompt}]
    resp = None
    for _ in range(6):  # handle pause_turn for long server-side tool loops
        resp = client.messages.create(
            model=CLAUDE_MODEL, max_tokens=max_tokens, system=system, messages=messages,
            tools=[{"type": "web_search_20250305", "name": "web_search", "max_uses": max_uses}])
        if resp.stop_reason == "pause_turn":
            messages = [messages[0], {"role": "assistant", "content": resp.content}]
            continue
        break
    return "".join(b.text for b in resp.content if getattr(b, "type", "") == "text").strip()


RESEARCH_SYSTEM = ("You are a meticulous digital-marketing analyst auditing an Indian hospital. Use web search. "
                   "Report ONLY what you actually find, always with source URLs. If something cannot be verified, "
                   "say 'NOT VERIFIED' - never guess ratings, follower counts or rankings. Be concise and factual.")


def research_all(client, name, city, website, speciality, competitors_hint):
    who = f"'{name}', {city}, India" + (f" (website: {website})" if website else "")
    spec = speciality or "multi-speciality"
    notes = {}
    log("researching Google Business Profile / reviews / maps visibility...")
    notes["google"] = claude_search(client, f"""For {who} find:
1. Google Business Profile / Google Maps listing: exists? claimed/verified signs? primary category, address, phone, hours, website link, photos.
2. Rating, total review count, examples of recent reviews (date + gist), whether the owner replies to reviews.
3. Maps visibility: does it appear when searching 'hospital in {city}' and '{spec} hospital in {city}'? Note position if visible, otherwise say NOT VERIFIED (maps rank cannot always be seen via web search).""", RESEARCH_SYSTEM)

    log("researching social media and WhatsApp...")
    notes["social"] = claude_search(client, f"""For {who} find:
1. Instagram and Facebook pages (URLs), follower counts, last post dates, posting frequency, engagement signs.
2. Content quality: doctor introductions, patient education, hospital updates, videos/reels, testimonials.
3. YouTube/LinkedIn if present.
4. WhatsApp Business: any wa.me / click-to-chat link, WhatsApp number on website/Google/social, business profile, signs of appointment handling.""", RESEARCH_SYSTEM)

    log("researching competitors...")
    hint = f"Include these if relevant: {competitors_hint}." if competitors_hint else ""
    notes["competitors"] = claude_search(client, f"""Identify 3-5 genuine nearby competitor hospitals of {who} (similar size/speciality, same city area). {hint}
For EACH: name, website URL, Google rating and review count, Instagram/Facebook presence (followers if visible), WhatsApp/appointment features, doctor profiles/schema/FAQ signs, anything notable in SEO. Mark unknown items NOT VERIFIED.""",
                                      RESEARCH_SYSTEM, max_uses=10, max_tokens=5000)
    return notes


# --------------------------------------------------------------------------------------
# 3. AI-platform visibility probe
# --------------------------------------------------------------------------------------
def ai_probe(client, name, city, speciality):
    queries = [f"Tell me about {name} in {city}, India. Address, specialities, emergency services, accreditations.",
               f"Which are the best {speciality or ''} hospitals in {city}, India? Rank the top 5."]
    results = {}

    def safe(label, fn):
        try:
            results[label] = [fn(q) for q in queries]
        except Exception as e:  # noqa: BLE001
            results[label] = f"ERROR/NOT TESTED: {type(e).__name__}: {str(e)[:150]}"

    # Claude (with web search, like claude.ai)
    safe("Claude (API + web search)", lambda q: claude_search(client, q, "Answer as a helpful assistant.", 3, 1200)[:1500])

    if os.getenv("OPENAI_API_KEY"):
        def gpt(q):
            r = requests.post("https://api.openai.com/v1/chat/completions", timeout=60,
                              headers={"Authorization": f"Bearer {os.environ['OPENAI_API_KEY']}"},
                              json={"model": os.getenv("OPENAI_MODEL", "gpt-4o-mini"),
                                    "messages": [{"role": "user", "content": q}]})
            return r.json()["choices"][0]["message"]["content"][:1500]
        safe("ChatGPT/OpenAI API (no browsing)", gpt)
    else:
        results["ChatGPT"] = "NOT TESTED (set OPENAI_API_KEY). Test manually in chatgpt.com with the same queries."

    if os.getenv("PERPLEXITY_API_KEY"):
        def pplx(q):
            r = requests.post("https://api.perplexity.ai/chat/completions", timeout=60,
                              headers={"Authorization": f"Bearer {os.environ['PERPLEXITY_API_KEY']}"},
                              json={"model": os.getenv("PERPLEXITY_MODEL", "sonar"),
                                    "messages": [{"role": "user", "content": q}]})
            return r.json()["choices"][0]["message"]["content"][:1500]
        safe("Perplexity", pplx)
    else:
        results["Perplexity"] = "NOT TESTED (set PERPLEXITY_API_KEY)."

    if os.getenv("GEMINI_API_KEY"):
        def gem(q):
            m = os.getenv("GEMINI_MODEL", "gemini-2.0-flash")
            r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{m}:generateContent",
                              params={"key": os.environ["GEMINI_API_KEY"]}, timeout=60,
                              json={"contents": [{"parts": [{"text": q}]}], "tools": [{"google_search": {}}]})
            return r.json()["candidates"][0]["content"]["parts"][0]["text"][:1500]
        safe("Gemini", gem)
    else:
        results["Gemini"] = "NOT TESTED (set GEMINI_API_KEY)."
    return {"queries": queries, "answers": results}


# --------------------------------------------------------------------------------------
# 4. Synthesis -> structured JSON
# --------------------------------------------------------------------------------------
SYNTH_SYSTEM = """You are a senior healthcare digital-marketing auditor. Using ONLY the evidence supplied
(website scan facts, research notes, AI-platform answers), produce the audit as JSON. Rules:
- Be evidence-based. Never invent numbers. If evidence is missing, status = "Unverified" and score = null.
- status is one of: Good, Partial, Poor, Missing, Unverified.  score is 0-10 (10 = best) or null.
- findings: 1-3 specific sentences. evidence: concrete facts/URLs. recommendation: one actionable sentence.
- For field 8 (privacy/compliance) only report what is visible; do NOT make legal conclusions, say 'indicative check, needs legal review'.
- For field 17 (maps ranking) be honest if rank could not be verified.
- Field 24 summarises benchmarking vs competitors. Field 25 summarises top gaps and how Nevic Labs-style solutions
  (AI chatbot/WhatsApp automation, SEO/AEO/GEO, schema & content, reputation management, appointment booking, social content) could close them.
Return ONLY valid JSON, no markdown fences."""

SCHEMA_HINT = """{
 "executive_summary": "4-6 sentence overview with biggest strengths and gaps",
 "fields": [ {"no":1,"status":"Good|Partial|Poor|Missing|Unverified","score":0-10 or null,
              "findings":"...","evidence":"...","recommendation":"..."}  ... exactly 25 items, no 1..25 ],
 "competitors": [ {"name":"","website":"","google_rating":"","review_count":"","instagram":"","facebook":"",
                   "whatsapp_or_booking":"","seo_aeo_notes":"","vs_target":"Ahead|Similar|Behind"} ],
 "opportunities": [ {"gap":"","impact":"High|Medium|Low","effort":"High|Medium|Low","priority":1,
                     "suggested_solution":""} ]
}"""


def extract_json(text):
    text = re.sub(r"^```(?:json)?|```$", "", text.strip(), flags=re.M).strip()
    i, j = text.find("{"), text.rfind("}")
    return json.loads(text[i:j + 1])


def synthesise(client, name, city, site_facts, page_text, notes, probe):
    payload = {
        "hospital": name, "city": city, "fields_to_audit": [dict(no=n, category=c, field=f, check=w) for n, c, f, w in FIELDS],
        "website_scan": site_facts, "website_text_samples": page_text,
        "research_google_maps": notes["google"], "research_social_whatsapp": notes["social"],
        "research_competitors": notes["competitors"], "ai_platform_probe": probe,
    }
    prompt = f"Audit data:\n{json.dumps(payload, ensure_ascii=False)[:60000]}\n\nReturn JSON in this shape:\n{SCHEMA_HINT}"
    for attempt in range(2):
        resp = client.messages.create(model=CLAUDE_MODEL, max_tokens=12000, system=SYNTH_SYSTEM,
                                      messages=[{"role": "user", "content": prompt}])
        txt = "".join(b.text for b in resp.content if b.type == "text")
        try:
            data = extract_json(txt)
            if len(data.get("fields", [])) == 25:
                return data
        except (json.JSONDecodeError, ValueError):
            pass
        prompt += "\n\nYour previous reply was not valid JSON with exactly 25 fields. Return ONLY the corrected JSON."
    raise RuntimeError("Could not obtain valid audit JSON from the model")


# --------------------------------------------------------------------------------------
# 5. Excel report
# --------------------------------------------------------------------------------------
FONT = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F3864")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
STATUS_COLOURS = {"Good": "C6EFCE", "Partial": "FFEB9C", "Poor": "F8CBAD", "Missing": "FFC7CE", "Unverified": "D9D9D9"}


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
        cell.fill = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def body(ws, r1, r2, ncols):
    for row in ws.iter_rows(min_row=r1, max_row=r2, max_col=ncols):
        for cell in row:
            cell.font = Font(name=FONT, size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = BORDER


def build_excel(path, name, city, website, data, site_facts, notes, probe):
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws = wb.create_sheet("Audit")

    # ---- Audit sheet (25 rows) ----
    heads = ["No.", "Category", "Audit field", "What to check", "Status", "Score (0-10)",
             "Findings", "Evidence / sources", "Recommendation"]
    ws.append(heads)
    style_header(ws, 1, len(heads))
    by_no = {int(f["no"]): f for f in data["fields"]}
    for n, cat, field, check in FIELDS:
        f = by_no.get(n, {})
        score = f.get("score")
        ws.append([n, cat, field, check, f.get("status", "Unverified"),
                   score if isinstance(score, (int, float)) else None,
                   f.get("findings", ""), f.get("evidence", ""), f.get("recommendation", "")])
    body(ws, 2, 26, len(heads))
    for col, w in zip("ABCDEFGHI", [6, 14, 24, 38, 12, 11, 55, 50, 50]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = "A1:I26"
    for status, colour in STATUS_COLOURS.items():
        ws.conditional_formatting.add("E2:E26", CellIsRule(operator="equal", formula=[f'"{status}"'],
                                                           fill=PatternFill("solid", bgColor=colour, fgColor=colour)))
    for r in range(2, 27):
        ws.cell(row=r, column=6).alignment = Alignment(horizontal="center", vertical="top")
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="center", vertical="top")

    # ---- Summary sheet (formulas drive the numbers) ----
    ws_sum["A1"] = "Hospital Digital Presence Audit"
    ws_sum["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3864")
    meta = [("Hospital", name), ("City", city), ("Website", website or "n/a"),
            ("Audit date", dt.date.today().strftime("%d %b %Y"))]
    for i, (k, v) in enumerate(meta, start=3):
        ws_sum.cell(row=i, column=1, value=k).font = Font(name=FONT, bold=True, size=10)
        ws_sum.cell(row=i, column=2, value=v).font = Font(name=FONT, size=10)
    ws_sum["A8"], ws_sum["B8"] = "Overall digital score (/100)", "=IFERROR(ROUND(AVERAGE(Audit!F2:F26)*10,0),\"n/a\")"
    ws_sum["A9"], ws_sum["B9"] = "Fields with a score", "=COUNT(Audit!F2:F26)"
    for r in (8, 9):
        ws_sum.cell(row=r, column=1).font = Font(name=FONT, bold=True, size=11)
        ws_sum.cell(row=r, column=2).font = Font(name=FONT, bold=True, size=11)
    ws_sum["B8"].number_format = "0"

    ws_sum["A11"], ws_sum["B11"] = "Status", "Count"
    style_header(ws_sum, 11, 2)
    for i, s in enumerate(STATUS_COLOURS, start=12):
        ws_sum.cell(row=i, column=1, value=s)
        ws_sum.cell(row=i, column=2, value=f'=COUNTIF(Audit!$E$2:$E$26,A{i})')
        ws_sum.cell(row=i, column=1).fill = PatternFill("solid", fgColor=STATUS_COLOURS[s])
    body(ws_sum, 12, 16, 2)
    for i, s in enumerate(STATUS_COLOURS, start=12):
        ws_sum.cell(row=i, column=1).fill = PatternFill("solid", fgColor=STATUS_COLOURS[s])

    ws_sum["D11"], ws_sum["E11"], ws_sum["F11"] = "Category", "Avg score (/10)", "Fields"
    style_header(ws_sum, 11, 6)
    ws_sum["C11"].fill = PatternFill(fill_type=None)
    ws_sum["C11"].border = Border()
    for i, c in enumerate(CATEGORIES, start=12):
        ws_sum.cell(row=i, column=4, value=c)
        ws_sum.cell(row=i, column=5, value=f'=IFERROR(AVERAGEIF(Audit!$B$2:$B$26,D{i},Audit!$F$2:$F$26),"n/a")').number_format = "0.0"
        ws_sum.cell(row=i, column=6, value=f'=COUNTIF(Audit!$B$2:$B$26,D{i})')
    for row in ws_sum.iter_rows(min_row=12, max_row=11 + len(CATEGORIES), min_col=4, max_col=6):
        for cell in row:
            cell.font = Font(name=FONT, size=10)
            cell.border = BORDER

    ws_sum["A24"] = "Executive summary"
    ws_sum["A24"].font = Font(name=FONT, bold=True, size=12, color="1F3864")
    ws_sum["A25"] = data.get("executive_summary", "")
    ws_sum.merge_cells("A25:F32")
    ws_sum["A25"].alignment = Alignment(wrap_text=True, vertical="top")
    ws_sum["A25"].font = Font(name=FONT, size=10)
    ws_sum["A34"] = ("Method note: Scores are AI-assisted judgements from publicly available evidence on the audit date. "
                     "'Unverified' means evidence could not be confirmed online. Google Maps ranking and AI answers vary by "
                     "location/time - re-check manually before client presentation. Compliance items are indicative, not legal advice.")
    ws_sum.merge_cells("A34:F37")
    ws_sum["A34"].alignment = Alignment(wrap_text=True, vertical="top")
    ws_sum["A34"].font = Font(name=FONT, size=9, italic=True, color="595959")
    for col, w in zip("ABCDEF", [30, 28, 3, 20, 16, 10]):
        ws_sum.column_dimensions[col].width = w

    # ---- Competitors ----
    wc = wb.create_sheet("Competitors")
    ch = ["Hospital", "Website", "Google rating", "Review count", "Instagram", "Facebook",
          "WhatsApp / booking", "SEO / AEO notes", "Vs target hospital"]
    wc.append(ch)
    style_header(wc, 1, len(ch))
    wc.append([f"{name} (TARGET)", website or "", "see Audit #16", "see Audit #16", "see Audit #18", "see Audit #18",
               "see Audit #20", "see Audit #9-14", "-"])
    for c in data.get("competitors", []):
        wc.append([c.get("name"), c.get("website"), c.get("google_rating"), c.get("review_count"), c.get("instagram"),
                   c.get("facebook"), c.get("whatsapp_or_booking"), c.get("seo_aeo_notes"), c.get("vs_target")])
    body(wc, 2, wc.max_row, len(ch))
    for col, w in zip("ABCDEFGHI", [28, 30, 14, 14, 30, 30, 30, 45, 16]):
        wc.column_dimensions[col].width = w
    wc.freeze_panes = "B2"

    # ---- Opportunities ----
    wo = wb.create_sheet("Opportunities")
    oh = ["Priority", "Digital gap", "Impact", "Effort", "Suggested solution (Nevic Labs)"]
    wo.append(oh)
    style_header(wo, 1, len(oh))
    ops = sorted(data.get("opportunities", []), key=lambda o: o.get("priority", 99))
    for o in ops:
        wo.append([o.get("priority"), o.get("gap"), o.get("impact"), o.get("effort"), o.get("suggested_solution")])
    body(wo, 2, max(wo.max_row, 2), len(oh))
    for col, w in zip("ABCDE", [9, 50, 10, 10, 70]):
        wo.column_dimensions[col].width = w

    # ---- Raw evidence ----
    wr = wb.create_sheet("Raw evidence")
    wr.append(["Source", "Content"])
    style_header(wr, 1, 2)
    raw = [("Website scan (JSON)", json.dumps(site_facts, indent=1, ensure_ascii=False)),
           ("Research: Google Maps & reviews", notes["google"]), ("Research: Social & WhatsApp", notes["social"]),
           ("Research: Competitors", notes["competitors"]),
           ("AI platform probe", json.dumps(probe, indent=1, ensure_ascii=False))]
    for k, v in raw:
        wr.append([k, v[:32000]])
    body(wr, 2, wr.max_row, 2)
    wr.column_dimensions["A"].width = 30
    wr.column_dimensions["B"].width = 140

    wb.save(path)
    return path


# --------------------------------------------------------------------------------------
# main
# --------------------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Hospital digital presence audit agent")
    ap.add_argument("--name", required=True, help="Hospital / clinic name")
    ap.add_argument("--city", required=True, help="City / area, e.g. 'Pimpri, Pune'")
    ap.add_argument("--website", default="", help="Website URL (if known)")
    ap.add_argument("--speciality", default="", help="Main speciality for maps/AI queries, e.g. cardiology")
    ap.add_argument("--competitors", default="", help="Optional comma-separated competitor names")
    ap.add_argument("--out", default="", help="Output .xlsx path")
    a = ap.parse_args()

    if not os.getenv("ANTHROPIC_API_KEY"):
        sys.exit("Set ANTHROPIC_API_KEY first.")
    client = get_client()

    website = a.website
    if not website:
        log("no website given - searching for it...")
        found = claude_search(client, f"What is the official website URL of '{a.name}' in {a.city}, India? "
                              "Reply with only the URL, or NONE if it has no website.", RESEARCH_SYSTEM, 3, 300)
        m = re.search(r"https?://[^\s)\]>\"']+", found)
        website = m.group(0) if m else ""
        log(f"website: {website or 'none found'}")

    if website:
        log("scanning website...")
        site_facts, page_text = scan_website(website)
    else:
        site_facts, page_text = {"reachable": False, "note": "No website found for this hospital"}, ""

    notes = research_all(client, a.name, a.city, website, a.speciality, a.competitors)
    log("probing AI platforms...")
    probe = ai_probe(client, a.name, a.city, a.speciality)
    log("synthesising 25-field audit...")
    data = synthesise(client, a.name, a.city, site_facts, page_text, notes, probe)

    out = a.out or f"{re.sub(r'[^A-Za-z0-9]+', '_', a.name).strip('_')}_Digital_Audit_{dt.date.today():%Y%m%d}.xlsx"
    build_excel(out, a.name, a.city, website, data, site_facts, notes, probe)
    log(f"done -> {out}")


if __name__ == "__main__":
    main()
