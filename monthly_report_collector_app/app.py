from __future__ import annotations

from datetime import datetime
from pathlib import Path

import streamlit as st

from report_collector import (
    DEFAULT_EXCLUDE_KEYWORDS,
    DEFAULT_INCLUDE_KEYWORDS,
    CollectorOptions,
    ProgressState,
    process_all_websites,
)


def download_button(label: str, path: Path | None, mime: str) -> None:
    if not path or not path.exists():
        return
    with path.open("rb") as handle:
        st.download_button(
            label=label,
            data=handle.read(),
            file_name=path.name,
            mime=mime,
            use_container_width=True,
        )


def render_progress(state: ProgressState, placeholders: dict[str, object]) -> None:
    placeholders["status"].info(state.message or "Working...")
    placeholders["metrics"].metric("Pages visited", state.pages_visited)
    placeholders["pdfs"].metric("PDF links discovered", state.pdf_links_discovered)
    placeholders["downloads"].metric("Reports downloaded", state.reports_downloaded)
    placeholders["duplicates"].metric("Duplicates skipped", state.duplicates_skipped)
    placeholders["failed"].metric("Failed downloads", state.failed_downloads)
    if state.current_website:
        placeholders["website"].caption(f"Current website: {state.current_website}")
    if state.current_file:
        placeholders["file"].caption(f"Current file: {state.current_file}")


def main() -> None:
    st.set_page_config(page_title="Monthly Commodity Report Collector", layout="wide")
    st.title("Monthly Commodity Report Collector")
    st.write(
        "This app collects monthly PDF reports from public websites, organizes them, "
        "creates an index, combines PDFs, and exports everything as a ZIP file."
    )

    with st.form("collector_form"):
        st.subheader("Input")
        url_text = st.text_area(
            "Website URLs",
            height=180,
            placeholder=(
                "https://www.example.com/monthly-reports\n"
                "https://www.example.com/archive\n"
                "https://www.example.com/statistics?page=0"
            ),
        )
        col1, col2 = st.columns(2)
        with col1:
            commodity = st.text_input("Commodity / Sector Name", value="Coal")
        with col2:
            source = st.text_input("Source Name", value="Ministry of Coal")

        current_year = datetime.now().year
        col1, col2 = st.columns(2)
        with col1:
            from_year = st.number_input("From Year", min_value=1900, max_value=current_year + 1, value=current_year - 5)
        with col2:
            to_year = st.number_input("To Year", min_value=1900, max_value=current_year + 1, value=current_year)

        st.subheader("Advanced Options")
        col1, col2, col3 = st.columns(3)
        with col1:
            combine_pdfs = st.checkbox("Combine all PDFs into one PDF", value=True)
            create_excel = st.checkbox("Create Excel index", value=True)
            create_csv = st.checkbox("Create CSV index", value=True)
        with col2:
            create_zip = st.checkbox("Create ZIP file", value=True)
            browser_fallback = st.checkbox("Use browser fallback for JavaScript-heavy websites", value=False)
            include_unknown_dates = st.checkbox("Include unknown-date PDFs", value=False)
        with col3:
            follow_pagination = st.checkbox("Follow pagination/archive links", value=True)
            skip_duplicates = st.checkbox("Skip duplicate PDFs", value=True)
            validate_pdfs = st.checkbox("Validate PDFs after download", value=True)

        col1, col2 = st.columns(2)
        with col1:
            max_pages = st.number_input("Maximum pages per website", min_value=1, max_value=500, value=50)
        with col2:
            delay_seconds = st.number_input("Delay between requests", min_value=0.0, max_value=30.0, value=1.0, step=0.5)

        st.subheader("Filtering Options")
        include_keywords = st.text_input("Include keywords", value=DEFAULT_INCLUDE_KEYWORDS)
        exclude_keywords = st.text_input("Exclude keywords", value=DEFAULT_EXCLUDE_KEYWORDS)

        submitted = st.form_submit_button("Start Collection", use_container_width=True)

    if "result" not in st.session_state:
        st.session_state.result = None

    if submitted:
        if not url_text.strip():
            st.error("Paste at least one website URL before starting.")
            return
        if int(from_year) > int(to_year):
            st.error("From Year must be less than or equal to To Year.")
            return

        options = CollectorOptions(
            commodity=commodity.strip() or "Commodity",
            source=source.strip() or "Unknown Source",
            from_year=int(from_year),
            to_year=int(to_year),
            combine_pdfs=combine_pdfs,
            create_excel=create_excel,
            create_csv=create_csv,
            create_zip=create_zip,
            browser_fallback=browser_fallback,
            include_unknown_dates=include_unknown_dates,
            follow_pagination=follow_pagination,
            skip_duplicates=skip_duplicates,
            validate_pdfs=validate_pdfs,
            include_keywords=include_keywords,
            exclude_keywords=exclude_keywords,
            max_pages_per_website=int(max_pages),
            delay_seconds=float(delay_seconds),
        )

        st.subheader("Progress")
        metric_cols = st.columns(5)
        placeholders = {
            "status": st.empty(),
            "metrics": metric_cols[0].empty(),
            "pdfs": metric_cols[1].empty(),
            "downloads": metric_cols[2].empty(),
            "duplicates": metric_cols[3].empty(),
            "failed": metric_cols[4].empty(),
            "website": st.empty(),
            "file": st.empty(),
        }

        with st.spinner("Collecting reports..."):
            try:
                result = process_all_websites(
                    url_text,
                    options,
                    progress_callback=lambda state: render_progress(state, placeholders),
                )
                st.session_state.result = result
                placeholders["status"].success("Collection completed.")
            except Exception as exc:
                st.exception(exc)
                return

    result = st.session_state.result
    if result:
        st.subheader("Results")
        summary = result.summary
        row1 = st.columns(4)
        row1[0].metric("Websites processed", summary.get("Total websites processed", 0))
        row1[1].metric("Pages visited", summary.get("Total pages visited", 0))
        row1[2].metric("PDF links discovered", summary.get("Total PDF links discovered", 0))
        row1[3].metric("Reports downloaded", summary.get("Total reports downloaded", 0))
        row2 = st.columns(4)
        row2[0].metric("Duplicates skipped", summary.get("Total duplicates skipped", 0))
        row2[1].metric("Failed downloads", summary.get("Total failed downloads", 0))
        row2[2].metric("Ignored PDFs", summary.get("Total ignored PDFs", 0))
        row2[3].metric("Invalid URLs", summary.get("Invalid URLs", 0))

        st.write(f"Combined PDF status: **{summary.get('Combined PDF status', 'unknown')}**")
        st.write(f"ZIP file status: **{summary.get('ZIP file status', 'unknown')}**")

        st.subheader("Download")
        col1, col2, col3, col4, col5 = st.columns(5)
        with col1:
            download_button("Download Final ZIP", result.zip_path, "application/zip")
        with col2:
            download_button(
                "Download Excel Index",
                result.index_path,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with col3:
            download_button("Download CSV Index", result.csv_path, "text/csv")
        with col4:
            download_button("Download Combined PDF", result.combined_pdf_path, "application/pdf")
        with col5:
            download_button("Download Log File", result.log_path, "text/plain")

        if result.records:
            st.subheader("Index Preview")
            st.dataframe(result.records, use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
