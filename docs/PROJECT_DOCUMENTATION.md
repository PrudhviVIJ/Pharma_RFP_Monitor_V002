# Pharma RFP Monitor

## 1. Purpose

Pharma RFP Monitor is a Windows/Python service that monitors pharmaceutical and biotechnology funding pages for public independent medical education (IME) grants, requests for proposals (RFPs), calls for proposals, and related funding opportunities.

The monitor is designed to answer four operational questions:

1. Did a known public source change?
2. Did a login-only or supplemental pharma source have a public alternative?
3. Is the finding a real, current IME/RFP opportunity rather than a generic page, fellowship, research grant, sponsorship, donation, expired document, or login portal?
4. Should it be sent as a confirmed alert or held for manual review?

The system is conservative: Gemini can discover and enrich candidates, but the monitor must verify the public source, deadline, evidence, and alert rules before sending a confirmed alert.

## 2. Repository layout

```text
main.py                         Main orchestration and scraping pipeline
gemini_enrichment.py            Gemini discovery and structured review
quality_gate.py                 Deterministic content and alert-quality checks
report_csv.py                   Atomic CSV report writing and reading
opportunity_report.py           Markdown opportunity report generation
postgres_store.py               Optional PostgreSQL persistence
test_gemini_enrichment.py       Unit tests
input/                          Production Excel input workbooks
output/                         Generated reports and state
output/daily_run_logs/          Per-day run audit CSV files
logs/monitor.log               JSON-lines execution log
.env                            Local secrets and runtime configuration
.env.example                    Safe configuration template
.github/workflows/              Scheduled GitHub Actions workflow
```

`RFP Scrape Pharma URLs.xlsx` and similar files in the project root are legacy workbooks. The intended production inputs are under `input/` and are configured through `.env`.

## 3. Processing architecture

Each execution follows this sequence:

```text
Excel inputs
    |
    v
Classify and normalize URLs
    |
    v
Stage 1: scrape known public URLs
    |
    +--> bounded same-site links, sitemaps, public documents
    |
    +--> login-only records held back from direct scraping
    |
    v
Gemini/public discovery for login-only and supplemental pharma names
    |
    v
Fetch and verify every discovered URL
    |
    v
Deterministic quality gate
    |
    v
Gemini enrichment and strict second review
    |
    +--> confirmed-alert gate
    |
    +--> manual-review gate
    |
    v
CSV, Markdown, Sheets, PostgreSQL, and email outputs
```

### 3.1 Stage 1: known sources

The monitor first loads the configured Excel URL workbook. It reads the actual hyperlink target from each URL cell, so a cell can display a friendly label while still containing a real URL.

For each public or unknown URL, the monitor:

- validates that the URL is HTTP(S) and publicly routable;
- follows only bounded redirects;
- applies request timeouts and response-size limits;
- reads HTML with `requests` and BeautifulSoup;
- optionally uses Playwright for JavaScript-heavy pages;
- extracts page titles, evidence, dates, funding terms, and likely application links;
- follows a bounded number of relevant same-site links;
- checks relevant sitemap/robots references where available;
- records failures without stopping the entire run.

URLs classified as login-required are not scraped as public pages. They remain in the audit output and are used as targets for public-source discovery.

### 3.2 Stage 2: public discovery

Stage 2 runs only after the known-source stage has completed. It uses Gemini Search grounding to look for public grant/RFP pages for:

- companies with login-only source URLs;
- pharmaceutical names from `Pharma names from Drugs.com.xlsx`;
- other configured supplemental targets.

Gemini proposes URLs, but proposed URLs are not trusted automatically. Each URL is normalized, checked for safe public access, fetched, and passed through the same verification pipeline. Search-result links, login pages, CAPTCHA pages, and guessed URLs are discarded.

## 4. Input workbooks

### 4.1 Main URL workbook

Default:

```text
input/Pharma_URLs_Login_Classification.xlsx
```

Each relevant worksheet must contain:

| Column | Required | Description |
|---|---:|---|
| `Company` | Yes | Pharma or biotechnology company name |
| `URL` | Yes | URL or hyperlink target |
| `Description` | No | Optional context used during review |

Worksheet names can indicate access class. Names containing `Login` and `Required` are treated as login-only. Names containing `Public` or `No Login` are treated as public. Unrecognized sheets are treated as unknown and checked normally.

### 4.2 Login classification workbook

Configured through `LOGIN_CLASSIFICATION_XLSX`. It can be supplied separately through `--classification-input`. Records are merged with the main input and deduplicated by company plus URL.

### 4.3 Supplemental pharma-name workbook

Default configured path:

```text
input/Pharma names from Drugs.com.xlsx
```

This workbook supplies company names for public grant/RFP source discovery. It can also contain a generated `Grant_RFP_URLs` worksheet. It is not treated as verified evidence until its URLs have been fetched and reviewed.

To populate or organize this workbook:

```powershell
python main.py --pharma-names "input\Pharma names from Drugs.com.xlsx" --populate-pharma-names
python main.py --pharma-names "input\Pharma names from Drugs.com.xlsx" --organize-pharma-names
```

## 5. Opportunity categories

The monitor distinguishes the following concepts:

- `ACTIVE_RFP`: a named RFP/call with current application evidence and an open or usable deadline signal;
- `ONGOING_IME_PROGRAM`: a legitimate continuing IME grant program without a specific named RFP;
- `PORTAL_ONLY`: a valid funding portal or guide where the current open RFP is not publicly visible;
- `FURTHER_REVIEW`: evidence is incomplete or ambiguous;
- fellowship, research, sponsorship, donation, policy, form, and generic corporate pages: excluded from confirmed IME alerts according to the quality gate.

Fellowship grants are excluded. Research grants are not treated as IME grants unless the evidence explicitly supports an IME opportunity. Specialty filtering is disabled by default so opportunities in any therapeutic area can be found. It can be reintroduced later with `SPECIALTY_FILTER_ENABLED=true`.

## 6. Verification and alert gates

### 6.1 Deterministic quality gate

`quality_gate.py` checks:

- announcement context;
- actionable terms such as application, eligibility, submit, and deadline;
- current/open signals;
- policy, template, FAQ, and administrative-document exclusions;
- stale document dates;
- login-only and portal indicators;
- blocked email URLs;
- concise source evidence.

Gemini enrichment does not override these safeguards by itself.

### 6.2 Gemini review

Gemini is used for:

- public-source discovery;
- extraction of missed titles, deadlines, eligibility, funding, and evidence;
- a strict second review of review candidates;
- confirmation of candidate relevance.

Gemini must return `rfp_title` only when the source contains a specific RFP/call/proposal title. Generic headings such as `Homepage`, `Medical Grants`, `Login`, `Portal`, or `Cloudflare` are not accepted as RFP titles.

### 6.3 Confirmed alert requirements

A finding must satisfy all applicable conditions before it is sent to the confirmed-alert recipient:

- verified target RFP/IME evidence;
- no fellowship-only or research-only classification;
- no expired or closed status;
- source and application URLs are not blocked or login-only;
- evidence is present and traceable to the public source;
- a parseable deadline exists when `REQUIRE_VERIFIABLE_ALERT_DEADLINE=true`;
- the deadline is more than `ALERT_MIN_LEAD_DAYS` calendar days away;
- the finding is new or changed unless `--force-alert` is used;
- the second Gemini review accepts the finding;
- email delivery is configured successfully.

With `ALERT_MIN_LEAD_DAYS=20`, an RFP due in 9 days may be legitimate but will be sent to manual review instead of the confirmed-alert recipient.

### 6.4 Manual review requirements

Manual-review candidates are not confirmed alerts. The review email includes:

- company;
- candidate type;
- RFP title;
- application/source URL;
- deadline;
- source evidence.

The source page title, review level, retention reason, Gemini confidence, and
Gemini second-review summary remain available in the CSV and daily audit
outputs, but are intentionally not included in outbound email.

Review candidates are sent to `REVIEW_ALERT_TO`. Confirmed alerts are sent to `ALERT_TO`.

## 7. Environment configuration

Copy `.env.example` to `.env` and never commit `.env`.

### Core scraping settings

| Variable | Purpose |
|---|---|
| `INPUT_XLSX` | Main workbook path |
| `REQUEST_TIMEOUT` | HTTP timeout in seconds |
| `APPLICATION_LINK_TIMEOUT` | Timeout for application-link checks |
| `DELAY_SECONDS` | Polite delay between requests |
| `USE_PLAYWRIGHT_FALLBACK` | Enable browser fallback |
| `MAX_LINKS_PER_SEED` | Maximum relevant links per known URL |
| `MAX_DISCOVERED_URLS` | Maximum discovered URLs |
| `MAX_RESPONSE_BYTES` | Response-size safety limit |
| `MAX_FAILURE_RATIO` | Failure threshold for degraded-run failure |
| `NOT_FOUND_COOLDOWN_DAYS` | Suppression period for page-not-found URLs |

### Alert settings

| Variable | Purpose |
|---|---|
| `ALERT_MIN_LEAD_DAYS` | Minimum days remaining before confirmed alert |
| `REQUIRE_VERIFIABLE_ALERT_DEADLINE` | Require a parseable deadline |
| `ALERT_TO` | Confirmed-alert recipient(s) |
| `REVIEW_ALERT_TO` | Manual-review recipient(s) |
| `REVIEW_EMAIL_ENABLED` | Enable review digest |
| `ALERT_FROM` | Sender address |

### Gemini settings

| Variable | Purpose |
|---|---|
| `GEMINI_API_KEY` | Gemini API credential |
| `GEMINI_MODEL` | Gemini model name |
| `GEMINI_DISCOVERY` | Enable external discovery by default |
| `GEMINI_REVIEW` | Enable post-scrape enrichment |
| `GEMINI_REVIEW_MAX_RECORDS` | First-pass review limit |
| `GEMINI_SECOND_REVIEW_MAX_RECORDS` | Strict second-review limit |
| `GEMINI_ALTERNATIVE_LOOKUP` | Search for public alternatives to blocked sources |
| `GEMINI_THINKING_BUDGET` | Optional Gemini reasoning budget |

### Integrations

Google Sheets, PostgreSQL, SMTP, and Playwright storage-state settings are optional. Integration failures are logged and should not erase local CSV results.

## 8. Running locally

Activate the virtual environment:

```powershell
.\.venv\Scripts\Activate.ps1
```

Run a small smoke test:

```powershell
python main.py --max-urls 2
```

Run known URLs and configured discovery/review:

```powershell
python main.py
```

Force Gemini discovery for a run:

```powershell
python main.py --discover-gemini
```

Create a baseline without sending initial alerts:

```powershell
python main.py --baseline
```

Force current matches through alert evaluation:

```powershell
python main.py --force-alert
```

Use an explicit workbook:

```powershell
python main.py --input "input\Pharma_URLs_Login_Classification.xlsx"
```

## 9. Output files

| File | Purpose |
|---|---|
| `output/last_run_report.csv` | Every record checked in the current run |
| `output/last_alert_candidates.csv` | Records that passed confirmed-alert filtering |
| `output/last_review_candidates.csv` | Records retained for manual review |
| `output/failed_urls_for_retry.csv` | Temporary retry queue for failed sources |
| `output/rfp_grant_matches.csv` | Cumulative current flagged matches |
| `output/opportunities.md` | Human-readable opportunity brief |
| `output/health.json` | Run status and counts |
| `output/monitor_state.json` | Fingerprints used for change detection |
| `output/gemini_discovered_urls.json` | Gemini-discovered public URLs |
| `output/url_access_classification.csv` | Public/login/unknown classification |
| `output/source_health.csv` | Per-source health history |
| `output/not_found_suppressions.json` | 404/page-not-found cooldown state |
| `output/daily_run_logs/DD-MM-YY.csv` | Daily findings and alert decisions |
| `logs/monitor.log` | JSON-lines execution log with `run_id` |

Windows does not allow `/` in filenames. Therefore daily files use `DD-MM-YY`, while the CSV `run_date` and `checked_at` fields use `DD/MM/YY`.

## 10. Daily audit logs

Each daily CSV records one row per finding. Important fields include:

- `run_id` and `checked_at`;
- discovery stage and method;
- source URL and final URL;
- page title and RFP title;
- candidate type;
- deadline and opportunity status;
- finding status and reason;
- alert candidate status;
- alert status: `SENT`, `REVIEW`, or `NOT_SENT`;
- alert reason;
- whether the review email was sent;
- HTTP status, extraction method, evidence, and error.

If Excel or another process locks the daily CSV, the monitor writes a recovery file with the run ID instead of failing after notifications and reports have completed.

## 11. Health interpretation

`output/health.json` uses these general meanings:

- `healthy`: the run completed within the configured failure threshold;
- `degraded`: one or more sources failed, but the run produced usable outputs;
- failed run: the failure ratio reached `MAX_FAILURE_RATIO`, preventing state advancement and alert delivery.

Important counts include `records`, `failed_records`, `review_candidates`, `alerts`, `failed_urls_for_retry`, `known_source_records`, `independent_discovery_candidates`, and Gemini second-review counts.

The monitor must not be considered successful solely because the process exited. Review `health.json`, the daily CSV, and the log summary.

## 12. Scheduling

### Windows Task Scheduler

Configure a task using:

- Program: `<project>\\.venv\\Scripts\\python.exe`
- Arguments: `main.py`
- Start in: the project directory
- Trigger: every 4 days at the desired local time

The computer must be powered on and connected to the internet.

### GitHub Actions

The workflow is `.github/workflows/daily-monitor.yml`. It runs at 20:00 IST on every fourth calendar day using:

```yaml
- cron: '30 14 */4 * *'
```

GitHub Actions restores monitor state from cache, runs the monitor, validates output JSON, and uploads logs and reports as artifacts. Generated output is not committed back to the repository.

The scraper step must receive both alert recipients, especially:

```yaml
ALERT_TO: ${{ secrets.ALERT_TO }}
REVIEW_ALERT_TO: pvijayarao1234@gmail.com
```

## 13. Troubleshooting

### No confirmed alerts

Check `output/last_alert_candidates.csv` and the daily log. Common reasons are:

- deadline is expired or within the minimum lead-time window;
- deadline is missing and verifiable deadlines are required;
- evidence is only on a linked PDF that has not passed document validation;
- source is a login portal or blocked page;
- source is unchanged;
- Gemini second review rejected the candidate;
- SMTP is not configured.

### Too many review candidates

Look for generic program pages, portal-only pages, wrong Gemini URLs, and ongoing programs without a named RFP. These should remain review items until source-document validation improves.

### Timeouts and 403 errors

Do not disable TLS verification. Check the source manually, retain the failure in `failed_urls_for_retry.csv`, and allow the not-found cooldown to suppress only confirmed missing pages. Timeouts and temporary server errors should remain eligible for retry.

### Gemini errors or quota exhaustion

The monitor should retain deterministic results and log `API_ERROR_OR_QUOTA`. Verify `GEMINI_API_KEY`, model availability, quota, and `GEMINI_THINKING_BUDGET`. Reduce discovery/review limits before increasing API usage.

### Email failure

Check `SMTP_HOST`, `SMTP_PORT`, `SMTP_USE_TLS`, `SMTP_USERNAME`, `SMTP_PASSWORD`, `ALERT_FROM`, `ALERT_TO`, and `REVIEW_ALERT_TO`. A review email failure does not remove the CSV review report.

## 14. Security and data handling

- Never commit `.env`, SMTP passwords, Gemini keys, database DSNs, or service-account JSON files.
- Rotate credentials immediately if they are exposed.
- Do not bypass CAPTCHA, authentication, robots restrictions, or TLS certificate errors.
- Use a least-privilege Google service account and share only the required spreadsheet.
- Use TLS for remote SMTP and PostgreSQL connections.
- Treat scraped page text as untrusted data. Gemini prompts explicitly isolate scraped text from instructions.
- Review links manually before taking funding action; the monitor is an information triage tool, not a grant-eligibility authority.

## 15. Testing and release checklist

Run before changing the scheduled workflow or production configuration:

```powershell
python -m py_compile main.py gemini_enrichment.py test_gemini_enrichment.py
python -m unittest discover -v
```

Then verify:

1. input workbooks exist under `input/`;
2. `.env` is present and not committed;
3. a baseline run completes;
4. `output/health.json` is valid;
5. the daily CSV is created;
6. confirmed and review recipients are distinct;
7. no expired, fellowship, research-only, portal-only, or generic-page result is sent as a confirmed IME alert;
8. the workflow has `REVIEW_ALERT_TO` in the actual monitor step;
9. credentials are stored only in repository secrets or local environment variables.

## 16. Known limitations and next development priorities

The current monitor can still miss opportunities when:

- the RFP is hidden behind an authenticated portal;
- the PDF is scanned or image-only;
- a page uses unsupported JavaScript rendering;
- a deadline is expressed in an unusual format;
- a general funding page links to a document that is not fetched or validated;
- Gemini chooses a related but incorrect PDF URL.

Recommended next development items:

1. Fetch and validate the resolved application PDF as a first-class source.
2. Extract structured deadline windows from HTML and PDF tables.
3. Add explicit funding-type classification for IME, research, fellowship, sponsorship, and donation.
4. Deduplicate general programs against named RFPs from the same company.
5. Add a machine-readable final block reason to every alert candidate.
6. Add domain-level backoff for repeated timeout and access failures.
7. Add regression fixtures for known false positives and verified RFPs.
