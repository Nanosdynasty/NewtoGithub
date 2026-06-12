# Monthly Commodity Report Collector

A deployable Streamlit app for collecting monthly commodity or sector PDF reports from public websites. Paste one or more URLs, choose a commodity, source, year range, and export options, then download a ZIP containing PDFs, indexes, raw link records, logs, and optional combined PDFs.

## Features

- Accepts multiple website URLs, one per line.
- Discovers direct, relative, absolute, queried, table, card, button, archive, and pagination PDF links.
- Filters links by year range, include keywords, exclude keywords, commodity relevance, and unknown-date handling.
- Downloads PDFs with browser-like headers, retry handling, streaming, delays, and per-file failure isolation.
- Validates PDFs by signature and `pypdf` readability.
- Detects month and year from link text, URL, file names, and nearby page text.
- Avoids duplicates by URL, cleaned file name, and SHA256 hash.
- Creates Excel and CSV indexes plus a raw discovered-link CSV.
- Optionally combines valid downloaded PDFs into a chronological master PDF.
- Builds a final ZIP for download from Streamlit.
- Writes a run log for troubleshooting.

## Folder Structure

```text
monthly_report_collector_app/
  app.py
  report_collector.py
  requirements.txt
  README.md
  .gitignore
  sample_urls.txt
```

Each run creates a temporary output folder like:

```text
monthly_report_collector_output/run_YYYYMMDD_HHMMSS/
  pdfs/
  combined/
  index/
  raw_links/
  logs/
  failed/
  zip/
```

## Install

```bash
pip install -r requirements.txt
```

## Run Locally

```bash
streamlit run app.py
```

## How To Use

Paste website URLs into the URL box, one per line. Enter the commodity or sector name, source name, from-year, and to-year. Choose advanced options such as combining PDFs, creating indexes, ZIP export, browser fallback, pagination, duplicate skipping, and PDF validation. Click **Start Collection**.

After completion, use the download buttons for the final ZIP, Excel index, CSV index, combined PDF, and log file.

## Include And Exclude Keywords

Include keywords make the collector prefer report-like links such as `monthly report`, `statistics`, `production`, `import`, and `export`.

Exclude keywords skip unrelated PDFs such as `tender`, `recruitment`, `notice`, `circular`, `advertisement`, and `vacancy`.

The matching is intentionally adjustable and forgiving: if a link is a PDF on a selected report page and it is not excluded, it can still be selected.

## Streamlit Community Cloud Deployment

1. Push this folder to a GitHub repository.
2. Go to Streamlit Community Cloud.
3. Create a new app.
4. Select the GitHub repository.
5. Set the main file as `app.py`.
6. Deploy.
7. Open the app and paste URLs.

## Troubleshooting

- If a website blocks downloads, increase the request delay and try fewer URLs.
- If a site loads links with JavaScript, enable browser fallback. Playwright is optional and may need extra setup on hosted environments.
- If valid reports are ignored, loosen include keywords or enable unknown-date PDFs.
- If combined PDF creation fails, inspect the log and the index for corrupt or failed-validation PDFs.
- If Streamlit download buttons do not appear, confirm the corresponding output option was selected.

## Known Limitations

- Some government and corporate websites block automated requests.
- JavaScript-heavy websites may require Playwright setup outside the default requirements.
- Month and year detection is heuristic and depends on the link text, URL, and nearby page text.
- The app avoids overloading websites, so large crawls can take time.

## Future Improvements

- Add source-wise combined PDFs.
- Add first-page PDF text extraction for deeper date detection.
- Add configurable crawl depth by URL pattern.
- Add a saved source profile library for common public report sites.
