
def main():
    candidate_records: List[Dict[str, str]] = []
    summary_records: List[Dict[str, str]] = []
    log_records: List[Dict[str, str]] = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context(
            viewport={"width": 1440, "height": 950},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/126.0.0.0 Safari/537.36"
            ),
        )
        page = context.new_page()

        for ward in WARD_NUMBERS:
            url = BASE_URL.format(ward)
            print(f"\n[{ward:02d}/34] Opening {url}")
            status = "OK"
            error = ""

            try:
                try:
                    response = page.goto(
                        url,
                        wait_until="domcontentloaded",
                        timeout=45000,
                    )
                    time.sleep(2.0)
                except PlaywrightTimeoutError:
                    print("Page load timed out; checking whether content arrived...")
                    time.sleep(3.0)
                    response = None

                html = page.content()
                text = clean(page.locator("body").inner_text(timeout=10000))
                http_status = str(response.status) if response else "unknown"

                if page_is_blocked(html, text):
                    print(
                        "\nThe site appears to be showing a block/CAPTCHA page.\n"
                        "If a verification step is visible, complete it in the browser.\n"
                        "Then return to this terminal and press Enter to retry this ward."
                    )
                    input("Press Enter after the page is accessible...")
                    page.goto(url, wait_until="domcontentloaded", timeout=45000)
                    time.sleep(2.0)
                    html = page.content()
                    text = clean(page.locator("body").inner_text(timeout=10000))
                    http_status = "retried"

                # Save the exact response HTML for auditing/debugging.
                (RAW / f"ward_{ward:02d}.html").write_text(
                    html, encoding="utf-8"
                )

                soup = BeautifulSoup(html, "html.parser")
                ward_candidates = candidate_rows_from_tables(soup, ward)
                metadata = extract_ward_metadata(soup, ward, text)
                enrich_summary(metadata, ward_candidates)

                if not ward_candidates:
                    status = "NO_CANDIDATE_TABLE"
                    error = (
                        "No table with candidate/name and vote columns was detected. "
                        "Raw HTML saved for inspection."
                    )
                else:
                    candidate_records.extend(ward_candidates)

                summary_records.append(metadata)
                print(
                    f"  HTTP: {http_status} | candidates found: "
                    f"{len(ward_candidates)} | status: {status}"
                )

            except Exception as exc:
                status = "ERROR"
                error = repr(exc)
                print(f"  ERROR: {error}")

            log_records.append({
                "Ward": ward,
                "URL": url,
                "HTTP Status": locals().get("http_status", ""),
                "Status": status,
                "Candidates Found": sum(
                    1 for r in candidate_records if r["Ward"] == ward
                ),
                "Error/Note": error,
            })

            # Save progress after every ward so interruption does not lose work.
            pd.DataFrame(candidate_records).to_csv(
                OUT / "bapatla_2014_candidates.csv",
                index=False,
                encoding="utf-8-sig",
            )
            pd.DataFrame(summary_records).to_csv(
                OUT / "bapatla_2014_ward_summary.csv",
                index=False,
                encoding="utf-8-sig",
            )
            pd.DataFrame(log_records).to_csv(
                OUT / "scrape_log.csv",
                index=False,
                encoding="utf-8-sig",
            )

        browser.close()

    candidates_df = pd.DataFrame(candidate_records)
    summary_df = pd.DataFrame(summary_records)
    log_df = pd.DataFrame(log_records)

    with pd.ExcelWriter(OUT / "bapatla_2014_wards.xlsx", engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Ward Summary", index=False)
        candidates_df.to_excel(writer, sheet_name="Candidate Details", index=False)
        log_df.to_excel(writer, sheet_name="Scrape Log", index=False)

    print("\nFinished.")
    print(f"Ward pages attempted: {len(log_records)}")
    print(f"Candidate records extracted: {len(candidate_records)}")
    print(f"Excel: {OUT / 'bapatla_2014_wards.xlsx'}")
    print(f"Raw HTML folder: {RAW.resolve()}")