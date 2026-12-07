# LeadForge Pro — Local-first lead discovery and verification

## Included
- Sign up/sign in and per-user lead records
- Dashboard, company table and advanced filters
- Automatic company discovery through the Tavily Search API
- Public website extraction for business emails and phone numbers
- Contact designation filters and manual contact capture
- Apollo decision-maker search integration (optional API key)\n- Hunter.io email-verification API integration (optional API key)
- Fallback email syntax + DNS resolution checks (not mailbox verification)
- Duplicate prevention for matching email, website domain and company name
- Background discovery and bulk verification jobs with progress view
- Excel (.xlsx) and CSV exports including verification statuses
- Ollama extraction endpoint for user-provided public text
- SQLite storage, suitable for a local 8 GB RAM computer

## Windows setup
1. Install Python 3.10+.
2. Extract this folder.
3. Run `run_windows.bat`.
4. Open http://127.0.0.1:5000 and create an account.
5. For web discovery, edit `.env` and add your Brave Search API key.
6. For mailbox verification, add your Hunter API key.
7. Restart the app after changing `.env`.

## API providers
- Search: Brave Search API (`BRAVE_SEARCH_API_KEY`). Obtain a key from https://brave.com/search/api/
- Email verification: Hunter API (`HUNTER_API_KEY`). See https://hunter.io/api
- Local AI: install Ollama from https://ollama.com/download/windows then run `ollama pull qwen3:1.7b`.

The app loads `.env` if `python-dotenv` is installed; otherwise set environment variables in PowerShell before launching:
`$env:TAVILY_API_KEY="your-key"`, `$env:APOLLO_API_KEY="your-key"`, and `$env:HUNTER_API_KEY="your-key"`.

## Important data and compliance notes
- Discovery uses Tavily for public web search and optionally Apollo for decision-maker search and only attempts a limited set of public website pages.
- The crawler checks robots.txt and skips pages where permission is disallowed or cannot be confirmed. It uses conservative timeouts and delays.
- It does not bypass logins, paywalls, CAPTCHAs or access controls, and it does not scrape LinkedIn.
- Contact discovery is based on details explicitly published on public pages. The extractor conservatively captures a name/title only when it finds a supported adjacent text pattern; coverage is incomplete and every result needs human review. Designation targeting informs the search query, and designation filtering works on captured/imported contacts.
- Website reachability is not proof a company is legitimate. DNS resolution is not proof an email mailbox exists.
- Apollo people search results may not include email addresses; enrichment can consume credits. Hunter results are provider results; review the returned status. Provider coverage and accuracy vary.
- Follow the applicable privacy, data protection, website terms, and anti-spam laws. Collect only appropriate business contact data and honor opt-outs.

## Troubleshooting
- "TAVILY_API_KEY is not configured": add the key to `.env` and restart.
- "Hunter API key not configured": the app will use DNS-level checks, which do not confirm mailboxes.
- Ollama unavailable: run `ollama serve` if needed, then `ollama pull qwen3:1.7b`.
- If the port is busy, close the other LeadForge window or change port 5000 in `app.py`.

This is a local MVP foundation, not a production-hardened public SaaS. Before internet-facing deployment add CSRF protection, rate limiting, secure cookies, HTTPS, a production WSGI server, secret management, migrations, audit logs and backups.

## Lead qualification updates

This version applies a strict decision-maker filter across web discovery, Apollo results, manual entry and CSV imports. Only CEO, Chairman/Chairperson and Managing Director titles are accepted; titles such as Owner, Founder, HR Manager and Procurement Manager are excluded unless the title also explicitly contains one of the accepted roles.

News, article, directory and aggregator search results are not saved as company records. LeadForge uses a lightweight rule-based organization-name extractor on publisher text, then searches Tavily for a likely official company website and only saves a record if a qualifying decision-maker is found on the official site. This avoids a slow local LLM dependency, but extraction is conservative and may miss company names that do not follow recognizable organization-name patterns.

Email checks reject malformed addresses and generic mailboxes such as info@ and careers@. Website/email-domain mismatch, non-construction industry, invalid email and website failures reduce the quality score. Phone numbers are normalized/validated with the `phonenumbers` library where possible. If it cannot identify a country, the number is retained with a validation note rather than being silently treated as verified.

### Apollo name enrichment and credits

Apollo search may return incomplete names. To request Apollo People Match enrichment for records with missing first/last names, add this to your private `.env` file:

```env
APOLLO_ENRICH_MISSING_NAMES=true
```

**Warning:** Apollo enrichment can consume credits. It is disabled by default. Enable it only if your Apollo plan and credit balance allow it. Restart LeadForge after changing `.env`.

### Install updated dependencies

Inside your existing virtual environment run:

```bash
pip install -r requirements.txt
```

Then restart LeadForge. Existing database records are not deleted. Older records with disallowed titles are hidden from the Companies page and excluded from exports; they remain in the database unless you manually delete them.
