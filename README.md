# ScraperPro — Universal Business Contact Scraper

A full-stack web scraping platform. Python backend scrapes business contact data from any website; Flask API + dashboard frontend lets you manage, visualise, and export results.

---

## Stack

| Layer | Technology |
|---|---|
| Scraper engine | Python · requests+BeautifulSoup · Selenium |
| API backend | Flask · Flask-CORS |
| Frontend | HTML · Tailwind CSS · Chart.js · Lucide icons |

---

## Setup (one time)

```bash
# 1. Install all Python dependencies
pip install -r requirements.txt

# 2. Google Chrome must be installed for JS rendering
#    Selenium downloads ChromeDriver automatically (no manual install)
```

---

## Running the full application

```bash
# Start the Flask API + dashboard server
python api.py
```

Then open **http://localhost:5000** in your browser.

---

## Deploying on Render

This project can be deployed to Render using Docker, which allows the scraper to keep its Selenium/Chrome support and serve both the dashboard and API from one Python web service.

1. Connect your GitHub repo to Render.
2. Add a new service using `Docker`.
3. Use the root `Dockerfile` and set the service to expose the Render `$PORT`.
4. Deploy the app and visit the assigned Render URL.

> Note: `scraper.db` and `output/` are stored on the container filesystem. They persist while the service is running, but not across redeploys. For long-term data persistence, migrate to external storage or a managed database later.

---

## Running the scraper from CLI

```bash
# Single business website (hotel, restaurant, clinic…)
python business_scraper.py --url "https://www.twins-hotel.de" --profile single --js always

# Directory / listing page (many businesses per page)
python business_scraper.py --url "https://www.yellowpages.com/search?search_terms=plumbers&geo_location_terms=Chicago" --profile yellowpages --pages 3

# Generic site, auto JS detection
python business_scraper.py --url "https://example-directory.com" --pages 5

# Show browser window (useful for debugging)
python business_scraper.py --url "https://example.com" --js always --no-headless

# Print only the requested markdown table
python business_scraper.py --url "https://example.com" --profile single --js never --table-only
```

---

## CLI Flags

| Flag | Default | Description |
|---|---|---|
| `--url` | *(required)* | Target URL |
| `--profile` | `generic` | `generic` · `yellowpages` · `yelp` · `single` |
| `--pages` | `5` | Max pages to paginate |
| `--js` | `auto` | `auto` · `always` · `never` |
| `--delay` | `1.5` | Seconds between pages |
| `--format` | `all` | `csv` · `json` · `xlsx` · `all` |
| `--concurrency` | `1` | Parallel page workers (static only) |
| `--no-headless` | off | Show Chrome window |
| `--output` | `output` | Output folder |
| `--loglevel` | `INFO` | `DEBUG` · `INFO` · `WARNING` |

---

## API Endpoints

| Method | Path | Description |
|---|---|---|
| `GET` | `/` | Dashboard SPA |
| `GET` | `/api/records` | Paginated records (supports `?q=`, `?status=`, `?page=`, `?per_page=`, `?sort=`) |
| `GET` | `/api/stats` | Aggregate statistics + output file list |
| `GET` | `/api/profiles` | Available scraper profiles |
| `POST` | `/api/scrape` | Trigger a scrape job (returns `job_id`) |
| `GET` | `/api/scrape/<job_id>` | Poll job status, live log, and results |
| `GET` | `/api/export/csv` | Download all records as UTF-8 CSV |
| `GET` | `/api/export/json` | Download all records as JSON |

---

## Dashboard Features

- **Dashboard** — stat cards, record quality donut chart, field coverage bars, top categories, recent records table
- **Records** — full searchable/filterable/paginated table with clickable phone/email/URL links · Export CSV & JSON
- **Run Scraper** — configure and launch a scrape job from the browser, live log streaming, auto-refresh on completion
- **Output Files** — list all output JSON files with record counts and sizes
- Dark / Light mode toggle (persists across sessions)
- Keyboard shortcuts: `Esc` closes modal · `Ctrl+K` focuses search

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `0 cards found` on a hotel/business URL | Use `--profile single --js always` |
| `403 Forbidden` | Add `--js always` — site blocks plain requests |
| `No data extracted` | Try `--no-headless` to watch what Chrome sees |
| Dashboard shows "API offline" | Run `python api.py` first |
| Chrome not found | Install [Google Chrome](https://www.google.com/chrome/) |
| Garbled characters in CSV | Open via dashboard export or double-click the file — BOM is already embedded |

---

> ⚠️ **Legal:** Always check a site's `robots.txt` and Terms of Service before scraping. Use responsibly.
