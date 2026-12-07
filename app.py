import os, csv, io, re, json, socket, threading, time, urllib.robotparser
from datetime import datetime
from urllib.parse import urlparse, urljoin
from concurrent.futures import ThreadPoolExecutor

import requests
from bs4 import BeautifulSoup
from flask import Flask, render_template, request, redirect, url_for, flash, Response, jsonify, abort
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, login_required, logout_user, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

try:
    import phonenumbers
except ImportError:
    phonenumbers = None

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(BASE_DIR, ".env"))
except ImportError:
    pass
app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-only-change-this-secret")
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///" + os.path.join(BASE_DIR, "leadforge.db")
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = 8 * 1024 * 1024
db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"
executor = ThreadPoolExecutor(max_workers=2)
HTTP = requests.Session()
HTTP.headers.update({"User-Agent": "LeadForge/1.0 (business research; contact: admin@example.invalid)"})

class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(180), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    def set_password(self, password): self.password_hash = generate_password_hash(password)
    def check_password(self, password): return check_password_hash(self.password_hash, password)

class Lead(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False, index=True)
    company = db.Column(db.String(220), nullable=False)
    website = db.Column(db.String(500))
    country = db.Column(db.String(100))
    industry = db.Column(db.String(160))
    employees = db.Column(db.String(80))
    contact_name = db.Column(db.String(180))
    job_title = db.Column(db.String(180))
    email = db.Column(db.String(240))
    phone = db.Column(db.String(100))
    source = db.Column(db.String(180), default="Manual")
    website_status = db.Column(db.String(80), default="Not checked")
    email_status = db.Column(db.String(100), default="Not checked")
    score = db.Column(db.Integer, default=0)
    notes = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

class Job(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False, index=True)
    job_type = db.Column(db.String(40), nullable=False, default="discovery")
    status = db.Column(db.String(30), default="Queued")
    progress = db.Column(db.Integer, default=0)
    message = db.Column(db.String(500), default="Waiting to start")
    query = db.Column(db.String(500))
    created_count = db.Column(db.Integer, default=0)
    error = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    finished_at = db.Column(db.DateTime)

@login_manager.user_loader
def load_user(user_id): return db.session.get(User, int(user_id))

def owned_leads(): return Lead.query.filter_by(user_id=current_user.id)
def owned_job(job_id): return db.session.query(Job).filter_by(id=job_id, user_id=current_user.id).first_or_404()

def normalize_url(url):
    url = (url or "").strip()
    if not url: return ""
    if not url.startswith(("http://", "https://")): url = "https://" + url
    return url

def domain_of(url):
    try: return (urlparse(normalize_url(url)).hostname or "").lower().removeprefix("www.")
    except Exception: return ""

def clean_text(value):
    return re.sub(r"\s+", " ", value or "").strip()

GENERIC_EMAIL_PREFIXES = {
    "info", "contact", "hello", "support", "sales", "admin", "office",
    "careers", "jobs", "hr", "招聘", "enquiries", "enquiry", "marketing",
    "accounts", "billing", "privacy", "noreply", "no-reply", "webmaster",
}
ALLOWED_ROLE_PATTERNS = (
    re.compile(r"\bchief executive officer\b", re.I),
    re.compile(r"\bceo\b", re.I),
    re.compile(r"\bchairman\b|\bchairperson\b|\bchairwoman\b", re.I),
    re.compile(r"\bmanaging director\b", re.I),
)
BLOCKED_SITE_TERMS = (
    "news", "press-release", "press_release", "blog", "article", "directory",
    "directories", "yellowpages", "yelp", "crunchbase", "zoominfo", "kompass",
    "linkedin.com", "facebook.com", "instagram.com", "wikipedia.org",
    "glassdoor", "indeed", "mapquest", "tripadvisor",
)
BLOCKED_RESULT_PHRASES = (
    "top construction companies", "list of construction companies",
    "construction companies in", "directory of", "company directory",
    "business directory", "city-by-city guide", "industry leaders",
    "best companies", "latest news", "press release", "market report",
)
CONSTRUCTION_TERMS = (
    "construction", "civil engineering", "building", "infrastructure",
    "contractor", "engineering services", "architectural", "earthmoving",
    "property development", "commercial builder", "residential builder",
)

def allowed_role(title):
    """Only accept CEO, Chairman/Chairperson, or Managing Director roles."""
    title = clean_text(title)
    if not title or re.search(r"\b(assistant|deputy|vice|former|ex[- ]|retired)\b", title, re.I):
        return False
    return bool(any(pattern.search(title) for pattern in ALLOWED_ROLE_PATTERNS))

def is_generic_email(email):
    email = (email or "").strip().lower()
    if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
        return False
    local = email.split("@", 1)[0].split("+", 1)[0]
    return local in GENERIC_EMAIL_PREFIXES or any(local.startswith(x + ".") for x in GENERIC_EMAIL_PREFIXES)

def valid_email_format(email):
    email = (email or "").strip()
    return bool(re.fullmatch(r"[A-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?(?:\.[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?)+", email, re.I))

def normalize_phone_number(phone, country=""):
    """Return E.164 when phonenumbers is installed; otherwise conservative digits-only validation."""
    raw = clean_text(phone)
    if not raw:
        return "", "Missing"
    if phonenumbers:
        try:
            region = {"Australia":"AU", "United States":"US", "USA":"US", "United Kingdom":"GB",
                      "UK":"GB", "Pakistan":"PK", "Canada":"CA", "India":"IN", "UAE":"AE"}.get(country, None)
            parsed = phonenumbers.parse(raw, region)
            if phonenumbers.is_valid_number(parsed):
                return phonenumbers.format_number(parsed, phonenumbers.PhoneNumberFormat.E164), "Valid"
            return raw, "Invalid phone number"
        except Exception:
            return raw, "Invalid phone number"
    digits = re.sub(r"\D", "", raw)
    if 7 <= len(digits) <= 15:
        return raw, "Plausible format (install phonenumbers for country validation)"
    return raw, "Invalid phone number"

def is_construction_industry(industry):
    value = (industry or "").lower()
    return any(term in value for term in CONSTRUCTION_TERMS)

def email_matches_website(email, website):
    email_domain = (email or "").lower().rsplit("@", 1)[-1] if "@" in (email or "") else ""
    site_domain = domain_of(website)
    if not email_domain or not site_domain:
        return False
    return email_domain == site_domain or email_domain.endswith("." + site_domain) or site_domain.endswith("." + email_domain)

def calculate_score(lead):
    """Quality score: personal valid email 25, reachable site 15, construction 20, senior role 20/15, matching domain 20."""
    score = 0
    email = (lead.email or "").strip()
    if email and valid_email_format(email) and not is_generic_email(email):
        status = (lead.email_status or "").lower()
        if "invalid" not in status and "not resolving" not in status and "error" not in status:
            score += 25
    if lead.website_status == "Reachable":
        score += 15
    if is_construction_industry(lead.industry):
        score += 20
    title = (lead.job_title or "").lower()
    if re.search(r"\b(ceo|chief executive officer|chairman|chairperson|chairwoman)\b", title):
        score += 20
    elif re.search(r"\bmanaging director\b", title):
        score += 15
    if email_matches_website(email, lead.website):
        score += 20
    return min(score, 100)

def is_directory_or_publisher(item):
    url = (item.get("url") or "").lower()
    title = clean_text(item.get("title", "")).lower()
    description = clean_text(item.get("description", "")).lower()
    combined = title + " " + description
    host = (urlparse(normalize_url(url)).hostname or "").lower()
    if any(term in host for term in BLOCKED_SITE_TERMS):
        return True
    if any(term in combined for term in BLOCKED_RESULT_PHRASES):
        return True
    path = (urlparse(normalize_url(url)).path or "").lower()
    if any(term in path for term in ("/news/", "/blog/", "/article/", "/press/", "/directory/", "/category/")):
        return True
    return False

def extract_company_mentions(text):
    """Conservative rule-based organization-name extraction from article text; no slow LLM call."""
    text = clean_text(text)
    patterns = [
        r"\b([A-Z][A-Za-z&.'’-]*(?:\s+[A-Z][A-Za-z&.'’-]*){0,5}\s+(?:Pty\s+Ltd|Pty\.\s*Ltd|Ltd|Limited|LLC|Inc\.?|Corporation|Corp\.?|Group|Holdings|Construction|Builders|Engineering))\b",
        r"\b([A-Z][A-Za-z&.'’-]*(?:\s+[A-Z][A-Za-z&.'’-]*){1,4}\s+(?:Infrastructure|Developments|Constructions|Contractors))\b",
    ]
    found=[]
    for pattern in patterns:
        for match in re.finditer(pattern, text):
            name=clean_text(match.group(1)).strip(" ,.;:")
            if len(name) > 3 and name.lower() not in {x.lower() for x in found}:
                found.append(name[:220])
    return found[:15]

def find_duplicate(user_id, company="", website="", email=""):
    # Exact email, normalized domain, then normalized company name.
    if email:
        found = Lead.query.filter_by(user_id=user_id, email=email.lower()).first()
        if found: return found
    domain = domain_of(website)
    if domain:
        for row in Lead.query.filter_by(user_id=user_id).filter(Lead.website.isnot(None)).all():
            if domain_of(row.website) == domain: return row
    norm = re.sub(r"[^a-z0-9]", "", (company or "").lower())
    if norm:
        for row in Lead.query.filter_by(user_id=user_id).all():
            if re.sub(r"[^a-z0-9]", "", row.company.lower()) == norm: return row
    return None

def website_check(url):
    url = normalize_url(url)
    if not url: return "Missing"
    try:
        r = HTTP.get(url, timeout=10, allow_redirects=True)
        return "Reachable" if r.status_code < 400 else f"HTTP {r.status_code}"
    except requests.RequestException: return "Unreachable"

def email_domain_check(email):
    email = (email or "").strip().lower()
    if not email: return "Missing"
    if not valid_email_format(email): return "Invalid format"
    if is_generic_email(email): return "Generic mailbox (not a personal contact)"
    domain = email.rsplit("@", 1)[1]
    try:
        socket.getaddrinfo(domain, 25)
        return "Domain resolves (mailbox not confirmed)"
    except socket.gaierror: return "Domain not resolving"
    except Exception: return "Could not verify"

def hunter_verify(email):
    key = os.environ.get("HUNTER_API_KEY", "").strip()
    if not key: return None
    try:
        r = HTTP.get("https://api.hunter.io/v2/email-verifier", params={"email": email, "api_key": key}, timeout=15)
        r.raise_for_status()
        data = r.json().get("data", {})
        status = data.get("status", "unknown")
        result = data.get("result", "unknown")
        score = data.get("score")
        return f"Hunter: {status} / {result}" + (f" ({score}/100)" if score is not None else "")
    except requests.RequestException as exc:
        return "Hunter error: " + str(exc)[:150]

def verify_one(lead):
    lead.website_status = website_check(lead.website)
    normalized_phone, phone_status = normalize_phone_number(lead.phone, lead.country)
    lead.phone = normalized_phone
    if lead.email:
        if not valid_email_format(lead.email):
            lead.email_status = "Invalid format"
        elif is_generic_email(lead.email):
            lead.email_status = "Generic mailbox (not a personal contact)"
        else:
            lead.email_status = hunter_verify(lead.email) or email_domain_check(lead.email)
    else:
        lead.email_status = "Missing"
    notes = lead.notes or ""
    notes = re.sub(r"\n?Phone check: [^\n]*", "", notes).strip()
    lead.notes = (notes + ("\n" if notes else "") + "Phone check: " + phone_status).strip()
    lead.score = calculate_score(lead)


def tavily_search(query, count=10, country=""):
    """Search the public web for company websites using Tavily."""
    key = os.environ.get("TAVILY_API_KEY", "").strip()
    if not key:
        raise RuntimeError("TAVILY_API_KEY is not configured. Add it to .env.")
    if country:
        query = f"{query} companies in {country}"
    payload = {
        "query": query,
        "search_depth": "basic",
        "max_results": min(max(int(count), 1), 20),
    }
    r = HTTP.post(
        "https://api.tavily.com/search",
        headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
        json=payload,
        timeout=30,
    )
    r.raise_for_status()
    return [
        {
            "url": item.get("url", ""),
            "title": item.get("title", ""),
            "description": item.get("content", ""),
        }
        for item in r.json().get("results", [])
    ]


def apollo_people_search(keywords, designation="", country="", count=10):
    """Search Apollo for business contacts. Search results do not guarantee email availability."""
    key = os.environ.get("APOLLO_API_KEY", "").strip()
    if not key:
        return []
    titles = [designation] if designation and allowed_role(designation) else [
        "CEO", "Chairman", "Managing Director"
    ]
    payload = {
        "person_titles": titles,
        "q_keywords": keywords[:200],
        "per_page": min(max(int(count), 1), 25),
        "page": 1,
    }
    if country:
        payload["person_locations"] = [country]
    r = HTTP.post(
        "https://api.apollo.io/api/v1/mixed_people/api_search",
        headers={
            "x-api-key": key,
            "Content-Type": "application/json",
            "Cache-Control": "no-cache",
            "accept": "application/json",
        },
        json=payload,
        timeout=30,
    )
    r.raise_for_status()
    data = r.json()
    return data.get("people", []) or data.get("contacts", [])


def apollo_enrich_person(person):
    """Use Apollo's people-match enrichment only when explicitly enabled (may consume credits)."""
    if not (os.environ.get("APOLLO_ENRICH_MISSING_NAMES", "false").lower() in {"1", "true", "yes"}):
        return person
    if person.get("first_name") and person.get("last_name"):
        return person
    person_id = person.get("id")
    key = os.environ.get("APOLLO_API_KEY", "").strip()
    if not person_id or not key:
        return person
    try:
        r = HTTP.post(
            "https://api.apollo.io/api/v1/people/match",
            headers={"x-api-key": key, "Content-Type": "application/json", "accept": "application/json"},
            params={"id": person_id, "reveal_personal_emails": "false"}, timeout=25
        )
        r.raise_for_status()
        data = r.json().get("person") or {}
        return {**person, **{k: v for k, v in data.items() if v not in (None, "")}}
    except requests.RequestException as exc:
        app.logger.warning("Apollo enrichment failed for person %s: %s", person_id, exc)
        return person

def add_apollo_contact_lead(user_id, person, country="", industry=""):
    person = apollo_enrich_person(person)
    org = person.get("organization") or {}
    company = clean_text(org.get("name") or person.get("organization_name") or "")
    if not company:
        return False
    website = org.get("website_url") or org.get("primary_domain") or ""
    if website and not website.startswith(("http://", "https://")):
        website = "https://" + website
    name = clean_text(person.get("name") or " ".join(
        x for x in [person.get("first_name"), person.get("last_name")] if x
    ))
    title = clean_text(person.get("title") or "")
    if not allowed_role(title):
        return False
    email = clean_text(person.get("email") or "").lower()
    if is_generic_email(email):
        email = ""
    duplicate = find_duplicate(user_id, company=company, website=website, email=email)
    if duplicate:
        # Fill gaps only; do not overwrite existing user-reviewed data.
        duplicate.contact_name = duplicate.contact_name or name
        duplicate.job_title = duplicate.job_title or title
        duplicate.email = duplicate.email or email
        duplicate.source = (duplicate.source or "") + " + Apollo"
        duplicate.score = calculate_score(duplicate)
        return False
    lead = Lead(
        user_id=user_id,
        company=company,
        website=website,
        country=country or org.get("country") or "",
        industry=industry or org.get("industry") or "",
        employees=str(org.get("estimated_num_employees") or ""),
        contact_name=name,
        job_title=title,
        email=email,
        source="Apollo People Search",
        email_status=("Apollo email status: " + str(person.get("email_status"))
                      if person.get("email_status") else "Not checked"),
        notes="Contact discovered through Apollo People Search. Email/phone enrichment may require separate API access and credits. Review before use.",
    )
    lead.score = calculate_score(lead)
    db.session.add(lead)
    return True

def robots_allowed(url):
    try:
        parsed = urlparse(url)
        robots_url = f"{parsed.scheme}://{parsed.netloc}/robots.txt"
        rp = urllib.robotparser.RobotFileParser()
        rp.set_url(robots_url); rp.read()
        return rp.can_fetch(HTTP.headers["User-Agent"], url)
    except Exception:
        # If robots cannot be retrieved, avoid crawling rather than assuming permission.
        return False

def extract_public_company_data(url):
    """Fetch a small set of public pages, respecting robots.txt and conservative timeouts."""
    base = normalize_url(url)
    parsed = urlparse(base)
    if not parsed.hostname: return {}
    candidate_urls = [base]
    for path in ["/about", "/about-us", "/contact", "/team", "/leadership", "/company"]:
        candidate_urls.append(urljoin(f"{parsed.scheme}://{parsed.netloc}", path))
    texts, emails, phones = [], set(), set()
    for page in candidate_urls[:6]:
        if not robots_allowed(page): continue
        try:
            response = HTTP.get(page, timeout=8, allow_redirects=True)
            if response.status_code >= 400 or "text/html" not in response.headers.get("Content-Type", ""): continue
            soup = BeautifulSoup(response.text[:1_500_000], "html.parser")
            for tag in soup(["script", "style", "noscript", "svg", "nav", "footer"]): tag.decompose()
            text = clean_text(soup.get_text(" ", strip=True))
            texts.append(text[:12000])
            for email in re.findall(r"[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}", response.text, re.I):
                if not any(x in email.lower() for x in ["example.", "wixpress", "sentry", "schema.org"]):
                    emails.add(email.lower())
            for phone in re.findall(r"(?:\+\d{1,3}[\s().-]?)?(?:\d[\s().-]?){7,14}\d", text):
                phone = clean_text(phone)
                if len(re.sub(r"\D", "", phone)) >= 8: phones.add(phone[:40])
        except requests.RequestException:
            continue
        time.sleep(0.7)
    combined_text = " ".join(texts)[:25000]
    contacts = []
    titles = ["Chief Executive Officer", "CEO", "Chairman", "Chairperson", "Managing Director"]
    # Conservative extraction: only capture a nearby human-name-like phrase explicitly adjacent to a listed role.
    for title in titles:
        patterns = [
            rf"\b([A-Z][a-z]+(?:\s+[A-Z][a-z]+){{1,3}})\s*[,|–—-]\s*{re.escape(title)}\b",
            rf"\b{re.escape(title)}\s*[:|–—-]\s*([A-Z][a-z]+(?:\s+[A-Z][a-z]+){{1,3}})\b"
        ]
        for pattern in patterns:
            match = re.search(pattern, combined_text)
            if match:
                candidate = {"name": match.group(1).strip(), "title": title}
                if allowed_role(candidate["title"]) and candidate not in contacts:
                    contacts.append(candidate)
                break
    return {"text": combined_text, "emails": sorted(emails), "phones": sorted(phones), "contacts": contacts}

def infer_company(title, url):
    title = clean_text(title)
    title = re.split(r"\s+[|–—-]\s+", title)[0].strip()
    if title.lower() not in {"home", "homepage", "about", "about us", "contact", "contact us", "welcome"} and title and len(title) > 2:
        return title[:220]
    domain = domain_of(url)
    return (domain.split(".")[0].replace("-", " ").title() if domain else "")

def add_discovered_lead(user_id, item, country, industry):
    """Save only genuine company-site results with an explicitly published target decision-maker."""
    url = normalize_url(item.get("url", ""))
    if not url or not domain_of(url) or is_directory_or_publisher(item):
        return False
    extracted = extract_public_company_data(url)
    contacts = [c for c in extracted.get("contacts", []) if allowed_role(c.get("title", ""))]
    if not contacts:
        return False
    company = infer_company(item.get("title", ""), url)
    # A search-result title that reads like editorial content is not a company name.
    if not company or any(x in company.lower() for x in BLOCKED_RESULT_PHRASES):
        return False
    contact = contacts[0]
    emails = [e for e in extracted.get("emails", []) if valid_email_format(e) and not is_generic_email(e)]
    email = next((e for e in emails if email_matches_website(e, url)), emails[0] if emails else "")
    phone = (extracted.get("phones") or [""])[0]
    phone, _phone_status = normalize_phone_number(phone, country)
    duplicate = find_duplicate(user_id, company=company, website=url, email=email)
    if duplicate:
        duplicate.contact_name = duplicate.contact_name or contact.get("name", "")
        duplicate.job_title = duplicate.job_title or contact.get("title", "")
        duplicate.email = duplicate.email or email
        duplicate.phone = duplicate.phone or phone
        duplicate.score = calculate_score(duplicate)
        return False
    lead = Lead(user_id=user_id, company=company, website=url, country=country,
                industry=industry, contact_name=contact.get("name", ""), job_title=contact.get("title", ""),
                email=email, phone=phone, source="Tavily + public website",
                notes=("Search result: " + clean_text(item.get("description", ""))[:900] +
                       ("\nPublic page text extracted for review: " + extracted.get("text", "")[:1800] if extracted.get("text") else "")))
    lead.score = calculate_score(lead)
    db.session.add(lead)
    return True

def discover_companies_mentioned_in_publisher(user_id, item, country, industry, limit=4):
    """For news/list pages, extract mentioned organizations then search for their own sites."""
    page_text = clean_text((item.get("title", "") or "") + " " + (item.get("description", "") or ""))
    page_url = normalize_url(item.get("url", ""))
    if page_url:
        page_data = extract_public_company_data(page_url)
        page_text += " " + (page_data.get("text", "") or "")
    mentions = extract_company_mentions(page_text)[:limit]
    added = 0
    for company_name in mentions:
        try:
            candidates = tavily_search(f'"{company_name}" official website', count=3, country=country)
        except Exception as exc:
            app.logger.info("Could not resolve company mention %s: %s", company_name, exc)
            continue
        for candidate in candidates:
            if is_directory_or_publisher(candidate):
                continue
            candidate_title = clean_text(candidate.get("title", "")).lower()
            candidate_domain = domain_of(candidate.get("url", ""))
            name_tokens = [t.lower() for t in re.findall(r"[A-Za-z0-9]+", company_name) if len(t) > 2]
            title_match = bool(name_tokens) and sum(1 for t in name_tokens if t in candidate_title) >= max(1, min(2, len(name_tokens)))
            domain_match = bool(candidate_domain) and any(t.replace("&", "and") in candidate_domain.replace("-", "") for t in name_tokens[:2])
            if not (title_match or domain_match):
                continue
            if add_discovered_lead(user_id, candidate, country, industry):
                added += 1
                break
    return added

def run_discovery_job(job_id, user_id, search_query, country, industry, designation, count):
    with app.app_context():
        job = db.session.get(Job, job_id)
        if not job: return
        try:
            job.status = "Running"; job.message = "Searching the web"; job.progress = 5; db.session.commit()
            added = 0
            results = tavily_search(search_query, count=count, country=country)
            total = len(results)
            skipped_publishers = 0
            skipped_no_target_contact = 0
            extracted_mentions = 0
            for idx, item in enumerate(results, start=1):
                if is_directory_or_publisher(item):
                    skipped_publishers += 1
                    mention_added = discover_companies_mentioned_in_publisher(user_id, item, country, industry)
                    added += mention_added
                    extracted_mentions += mention_added
                elif add_discovered_lead(user_id, item, country, industry):
                    added += 1
                else:
                    skipped_no_target_contact += 1
                db.session.commit()
                job.progress = min(65, 10 + int(idx / max(total, 1) * 55))
                job.created_count = added
                job.message = f"Tavily: reviewed {idx} of {total} company results; added {added}"
                db.session.commit()

            apollo_key = os.environ.get("APOLLO_API_KEY", "").strip()
            if apollo_key:
                job.message = "Searching Apollo for matching decision-makers"
                db.session.commit()
                people = apollo_people_search(search_query, designation, country, count)
                people_total = len(people)
                apollo_added = 0
                for idx, person in enumerate(people, start=1):
                    if add_apollo_contact_lead(user_id, person, country, industry):
                        apollo_added += 1
                    db.session.commit()
                    job.progress = min(95, 65 + int(idx / max(people_total, 1) * 30))
                    job.created_count = added + apollo_added
                    job.message = f"Apollo: reviewed {idx} of {people_total} people; added {apollo_added}"
                    db.session.commit()
                added += apollo_added

            job.status = "Completed"; job.progress = 100
            job.message = (f"Discovery finished. Added {added} qualified contacts; skipped {skipped_publishers} news/directory results "
                           f"and {skipped_no_target_contact} results without a CEO, Chairman or Managing Director. "
                           f"Publisher pages yielded {extracted_mentions} qualified company records after official-site checks.")
            job.finished_at = datetime.utcnow(); db.session.commit()
        except Exception as exc:
            db.session.rollback()
            job = db.session.get(Job, job_id)
            if job:
                job.status = "Failed"; job.error = str(exc)[:1000]; job.message = f"Discovery failed: {str(exc)[:180]}"; job.finished_at = datetime.utcnow()
                db.session.commit()

def run_verify_job(job_id, user_id):
    with app.app_context():
        job = db.session.get(Job, job_id)
        if not job: return
        try:
            job.status = "Running"; job.message = "Verifying saved leads"; db.session.commit()
            rows = Lead.query.filter_by(user_id=user_id).all()
            total = len(rows)
            for idx, lead in enumerate(rows, 1):
                verify_one(lead)
                if idx % 5 == 0 or idx == total:
                    job.progress = int(idx / max(total, 1) * 100)
                    job.message = f"Checked {idx} of {total} leads"
                    db.session.commit()
            job.status = "Completed"; job.progress = 100; job.message = f"Verification finished for {total} leads."
            job.finished_at = datetime.utcnow(); db.session.commit()
        except Exception as exc:
            db.session.rollback()
            job = db.session.get(Job, job_id)
            if job:
                job.status = "Failed"; job.error = str(exc)[:1000]; job.message = "Verification could not complete"; job.finished_at = datetime.utcnow()
                db.session.commit()

@app.route("/")
def index(): return redirect(url_for("dashboard") if current_user.is_authenticated else url_for("login"))

@app.route("/signup", methods=["GET", "POST"])
def signup():
    if request.method == "POST":
        name=request.form.get("name","").strip(); email=request.form.get("email","").strip().lower(); password=request.form.get("password","")
        if not name or not email or len(password)<8: flash("Enter your name, email and a password of at least 8 characters.","danger")
        elif User.query.filter_by(email=email).first(): flash("An account with this email already exists.","warning")
        else:
            user=User(name=name,email=email); user.set_password(password); db.session.add(user); db.session.commit(); login_user(user); return redirect(url_for("dashboard"))
    return render_template("auth.html", mode="signup")

@app.route("/login", methods=["GET","POST"])
def login():
    if request.method=="POST":
        user=User.query.filter_by(email=request.form.get("email","").strip().lower()).first()
        if user and user.check_password(request.form.get("password","")): login_user(user); return redirect(url_for("dashboard"))
        flash("Incorrect email or password.","danger")
    return render_template("auth.html",mode="login")

@app.route("/logout")
@login_required
def logout(): logout_user(); return redirect(url_for("login"))

@app.route("/dashboard")
@login_required
def dashboard():
    leads=owned_leads(); qualified=[x for x in leads.order_by(Lead.created_at.desc()).all() if allowed_role(x.job_title)]
    total=len(qualified)
    verified=sum(1 for x in qualified if x.website_status=="Reachable" and x.email_status.startswith("Hunter: valid"))
    pending=sum(1 for x in qualified if x.website_status=="Not checked")
    recent=qualified[:8]
    jobs=db.session.query(Job).filter_by(user_id=current_user.id).order_by(Job.created_at.desc()).limit(5).all()
    return render_template("dashboard.html",total=total,verified=verified,pending=pending,recent=recent,jobs=jobs)

@app.route("/companies")
@login_required
def companies():
    q=request.args.get("q","").strip(); country=request.args.get("country","").strip(); industry=request.args.get("industry","").strip()
    size=request.args.get("size","").strip(); designation=request.args.get("designation","").strip()
    website_status=request.args.get("website_status","").strip(); email_status=request.args.get("email_status","").strip()
    min_score=request.args.get("min_score","").strip(); source=request.args.get("source","").strip()
    query=owned_leads()
    if q:
        like=f"%{q}%"; query=query.filter(db.or_(Lead.company.ilike(like),Lead.website.ilike(like),Lead.contact_name.ilike(like),Lead.email.ilike(like),Lead.phone.ilike(like)))
    if country: query=query.filter(Lead.country.ilike(f"%{country}%"))
    if industry: query=query.filter(Lead.industry.ilike(f"%{industry}%"))
    if size: query=query.filter(Lead.employees==size)
    if designation: query=query.filter(Lead.job_title.ilike(f"%{designation}%"))
    if website_status: query=query.filter(Lead.website_status==website_status)
    if email_status: query=query.filter(Lead.email_status.ilike(f"%{email_status}%"))
    if min_score.isdigit(): query=query.filter(Lead.score>=int(min_score))
    if source: query=query.filter(Lead.source.ilike(f"%{source}%"))
    rows=[row for row in query.order_by(Lead.created_at.desc()).all() if allowed_role(row.job_title)]
    countries=[x[0] for x in db.session.query(Lead.country).filter_by(user_id=current_user.id).distinct().all() if x[0]]
    industries=[x[0] for x in db.session.query(Lead.industry).filter_by(user_id=current_user.id).distinct().all() if x[0]]
    return render_template("companies.html",leads=rows,q=q,country=country,industry=industry,size=size,countries=countries,industries=industries,
        designation=designation,website_status=website_status,email_status=email_status,min_score=min_score,source=source)

@app.route("/discover",methods=["GET","POST"])
@login_required
def discover():
    if request.method=="POST":
        keywords=request.form.get("keywords","").strip(); country=request.form.get("country","").strip()
        industry=request.form.get("industry","").strip(); designation=request.form.get("designation","").strip()
        if designation and not allowed_role(designation):
            flash("Choose CEO, Chairman or Managing Director only.", "danger")
            return redirect(url_for("discover"))
        count=min(max(int(request.form.get("count",10)),1),20)
        if not keywords: flash("Enter a company type or search phrase.","danger"); return redirect(url_for("discover"))
        parts=[keywords]
        if industry: parts.append(industry)
        if country: parts.append(country)
        if designation: parts.append(designation)
        query=" ".join(parts)
        job=Job(user_id=current_user.id,job_type="discovery",status="Queued",progress=0,message="Queued for discovery",query=query)
        db.session.add(job); db.session.commit()
        executor.submit(run_discovery_job,job.id,current_user.id,query,country,industry,designation,count)
        flash("Discovery job queued. You can continue using the app while it runs.","success")
        return redirect(url_for("jobs"))
    return render_template("discover.html")

@app.route("/verify-all",methods=["POST"])
@login_required
def verify_all():
    job=Job(user_id=current_user.id,job_type="verification",status="Queued",progress=0,message="Queued for verification",query="All saved leads")
    db.session.add(job); db.session.commit()
    executor.submit(run_verify_job,job.id,current_user.id)
    flash("Verification job queued in the background.","success")
    return redirect(url_for("jobs"))

@app.route("/jobs")
@login_required
def jobs():
    rows=db.session.query(Job).filter_by(user_id=current_user.id).order_by(Job.created_at.desc()).limit(50).all()
    return render_template("jobs.html",jobs=rows)

@app.route("/jobs/<int:job_id>/status")
@login_required
def job_status(job_id):
    job=owned_job(job_id)
    return jsonify({"id":job.id,"status":job.status,"progress":job.progress,"message":job.message,"error":job.error or ""})

@app.route("/leads/new",methods=["GET","POST"])
@login_required
def new_lead():
    if request.method=="POST":
        company=request.form.get("company","").strip()
        if not company: flash("Company name is required.","danger"); return redirect(url_for("new_lead"))
        job_title=request.form.get("job_title", "").strip()
        if not allowed_role(job_title):
            flash("Only CEO, Chairman or Managing Director contacts can be added.", "danger")
            return redirect(url_for("new_lead"))
        website=normalize_url(request.form.get("website")); email=request.form.get("email","").strip().lower()
        duplicate=find_duplicate(current_user.id,company,website,email)
        if duplicate: flash(f"Possible duplicate: {duplicate.company} already exists. Open that record instead.","warning"); return redirect(url_for("lead_detail",lead_id=duplicate.id))
        lead=Lead(user_id=current_user.id,company=company,website=website,country=request.form.get("country","").strip(),
            industry=request.form.get("industry","").strip(),employees=request.form.get("employees","").strip(),
            contact_name=request.form.get("contact_name","").strip(),job_title=job_title,
            email=email,phone=request.form.get("phone","").strip(),source="Manual")
        lead.score=calculate_score(lead); db.session.add(lead); db.session.commit()
        flash("Lead added.","success"); return redirect(url_for("companies"))
    return render_template("lead_form.html",lead=None)

@app.route("/leads/<int:lead_id>")
@login_required
def lead_detail(lead_id):
    lead=owned_leads().filter_by(id=lead_id).first_or_404()
    return render_template("lead_detail.html",lead=lead)

@app.route("/leads/<int:lead_id>/verify",methods=["POST"])
@login_required
def verify_lead(lead_id):
    lead=owned_leads().filter_by(id=lead_id).first_or_404(); verify_one(lead); db.session.commit()
    flash("Checks completed. Review the provider status carefully.","info"); return redirect(url_for("lead_detail",lead_id=lead.id))

@app.route("/leads/<int:lead_id>/delete",methods=["POST"])
@login_required
def delete_lead(lead_id):
    lead=owned_leads().filter_by(id=lead_id).first_or_404(); db.session.delete(lead); db.session.commit()
    flash("Lead deleted.","success"); return redirect(url_for("companies"))


def normalize_csv_header(value):
    """Normalize CSV column labels from different lead providers."""
    return re.sub(r"[^a-z0-9]+", "", (value or "").strip().lower())


def csv_value(row, aliases):
    """Read the first non-empty value matching any normalized alias."""
    for alias in aliases:
        value = row.get(normalize_csv_header(alias), "")
        if value is not None and str(value).strip():
            return str(value).strip()
    return ""


@app.route("/import", methods=["GET", "POST"])
@login_required
def import_csv():
    if request.method == "POST":
        file = request.files.get("file")
        if not file or not file.filename or not file.filename.lower().endswith(".csv"):
            flash("Please select a CSV file.", "danger")
            return redirect(url_for("import_csv"))

        raw = file.stream.read()
        if not raw:
            flash("The uploaded CSV file is empty.", "danger")
            return redirect(url_for("import_csv"))

        # Handle common exports from Excel, Lusha and other CRMs.
        try:
            content = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            content = raw.decode("cp1252", errors="replace")

        sample = content[:8192]
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel

        reader = csv.DictReader(io.StringIO(content, newline=""), dialect=dialect)
        if not reader.fieldnames:
            flash("Could not find a header row in this CSV. Please export it with column names.", "danger")
            return redirect(url_for("import_csv"))

        # Normalize headers so e.g. 'Company Name', 'company_name' and 'COMPANY NAME'
        # can all be mapped consistently.
        normalized_rows = []
        for original in reader:
            row = {
                normalize_csv_header(key): value
                for key, value in (original or {}).items()
                if key is not None
            }
            normalized_rows.append(row)

        added = 0
        duplicates = 0
        missing_company = 0
        invalid_rows = 0
        filtered_roles = 0

        for row in normalized_rows:
            company = csv_value(row, [
                "company", "company name", "company_name", "organization",
                "organization name", "account name", "employer"
            ])

            website = csv_value(row, [
                "website", "company website", "website url", "company url",
                "domain", "company domain", "organization website"
            ])
            email = csv_value(row, [
                "email", "email address", "work email", "business email",
                "professional email", "contact email"
            ]).lower()

            # Some contact exports split a person's name into first/last columns.
            contact_name = csv_value(row, [
                "contact name", "full name", "name", "person name"
            ])
            if not contact_name:
                first = csv_value(row, ["first name", "firstname", "given name"])
                last = csv_value(row, ["last name", "lastname", "surname", "family name"])
                contact_name = " ".join(part for part in (first, last) if part).strip()

            job_title = csv_value(row, [
                "job title", "title", "position", "designation", "seniority title", "contact title"
            ])
            if not allowed_role(job_title):
                filtered_roles += 1
                continue

            if not company:
                missing_company += 1
                continue

            try:
                website = normalize_url(website) if website else ""
                if email and (not valid_email_format(email) or is_generic_email(email)):
                    email = ""
                raw_phone = csv_value(row, ["phone", "phone number", "mobile", "mobile phone", "direct dial", "business phone"])
                normalized_phone, _phone_status = normalize_phone_number(raw_phone, csv_value(row, ["country", "company country", "location country", "contact country"]))
                duplicate = find_duplicate(current_user.id, company, website, email)
                if duplicate:
                    duplicates += 1
                    # Preserve existing values, but fill empty fields from the new import.
                    duplicate.contact_name = duplicate.contact_name or contact_name
                    duplicate.job_title = duplicate.job_title or job_title
                    duplicate.email = duplicate.email or email
                    duplicate.phone = duplicate.phone or normalized_phone
                    continue

                lead = Lead(
                    user_id=current_user.id,
                    company=company[:220],
                    website=website[:500],
                    country=csv_value(row, [
                        "country", "company country", "location country", "contact country"
                    ])[:100],
                    industry=csv_value(row, [
                        "industry", "company industry", "primary industry"
                    ])[:160],
                    employees=csv_value(row, [
                        "employees", "company size", "employee count",
                        "number of employees", "employees range"
                    ])[:80],
                    contact_name=contact_name[:180],
                    job_title=job_title[:180],
                    email=email[:240],
                    phone=normalized_phone[:100],
                    source="CSV import",
                    notes="Phone check: " + _phone_status
                )
                lead.email_status = ("Generic mailbox (not a personal contact)" if not email and csv_value(row, ["email", "email address", "work email", "business email", "professional email", "contact email"]) else "Not checked")
                lead.score = calculate_score(lead)
                db.session.add(lead)
                added += 1
            except Exception:
                invalid_rows += 1
                app.logger.exception("Skipping invalid CSV row during import")

        db.session.commit()
        summary = f"Imported {added} new leads; skipped {duplicates} duplicates."
        if missing_company:
            summary += f" {missing_company} rows had no recognized company-name value."
        if filtered_roles:
            summary += f" {filtered_roles} rows were filtered out because the title was not CEO, Chairman or Managing Director."
        if invalid_rows:
            summary += f" {invalid_rows} rows could not be imported."
        flash(summary, "success" if added else "warning")
        return redirect(url_for("companies"))

    return render_template("import.html")

@app.route("/export.csv")
@login_required
def export_csv():
    rows=[x for x in owned_leads().order_by(Lead.created_at.desc()).all() if allowed_role(x.job_title)]; output=io.StringIO(); writer=csv.writer(output)
    writer.writerow(["company","website","country","industry","employees","contact_name","job_title","email","phone","website_status","email_status","score","source","created_at","notes"])
    for x in rows: writer.writerow([x.company,x.website,x.country,x.industry,x.employees,x.contact_name,x.job_title,x.email,x.phone,x.website_status,x.email_status,x.score,x.source,x.created_at.isoformat(),x.notes or ""])
    return Response(output.getvalue(),mimetype="text/csv",headers={"Content-Disposition":"attachment; filename=leadforge_leads.csv"})

@app.route("/export.xlsx")
@login_required
def export_xlsx():
    rows=[x for x in owned_leads().order_by(Lead.created_at.desc()).all() if allowed_role(x.job_title)]
    wb=Workbook(); ws=wb.active; ws.title="LeadForge Leads"
    headers=["Company","Website","Country","Industry","Employees","Contact Name","Job Title","Email","Phone","Website Status","Email Verification","Score","Source","Created At","Notes / Phone Validation"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="6246EA"); cell.alignment=Alignment(vertical="center")
    for x in rows:
        ws.append([x.company,x.website,x.country,x.industry,x.employees,x.contact_name,x.job_title,x.email,x.phone,x.website_status,x.email_status,x.score,x.source,x.created_at.strftime("%Y-%m-%d %H:%M"),x.notes or ""])
    ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
    for col in ws.columns:
        letter=col[0].column_letter
        ws.column_dimensions[letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,12),38)
    output=io.BytesIO(); wb.save(output); output.seek(0)
    return Response(output.getvalue(),mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition":"attachment; filename=leadforge_leads.xlsx"})

@app.route("/ai")
@login_required
def ai_page(): return render_template("ai.html")

@app.route("/ai/analyze",methods=["POST"])
@login_required
def ai_analyze():
    text=request.form.get("text","").strip()
    if not text: return render_template("ai.html",result="Please enter text to analyze.")
    try:
        response=HTTP.post("http://localhost:11434/api/generate",json={"model":os.environ.get("OLLAMA_MODEL","qwen3:1.7b"),
            "prompt":"Extract only explicitly stated B2B lead information. Return JSON keys company, website, country, industry, contact_name, job_title, email, phone. Use null when missing. Never invent data.\n\n"+text,"stream":False,"think":False,"format":"json","options":{"temperature":0.1}},timeout=300)
        response.raise_for_status(); result=response.json().get("response","")
    except requests.RequestException as exc: result="Could not connect to Ollama. Run: ollama pull qwen3:1.7b\n\n"+str(exc)
    return render_template("ai.html",result=result,source_text=text)

@app.route("/settings")
@login_required
def settings():
    return render_template("settings.html",
                           tavily_configured=bool(os.environ.get("TAVILY_API_KEY")),
                           apollo_configured=bool(os.environ.get("APOLLO_API_KEY")),
                           hunter_configured=bool(os.environ.get("HUNTER_API_KEY")))

with app.app_context(): db.create_all()

if __name__=="__main__":
    app.run(host="127.0.0.1",port=5000,debug=True)
