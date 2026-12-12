"""CrossRef & Scopus DOI / EID Resolution Pipeline.

Interactive 3-stage CLI utility for:
1. Resolving publication titles into DOIs via the CrossRef REST API.
2. Performing reverse DOI-to-title lookup via CrossRef for manual accuracy checks.
3. Retrieving Scopus EIDs from verified DOIs via the Elsevier Scopus Search API.
"""

import getpass
import os
import urllib.parse

from openpyxl import Workbook, load_workbook
import requests
from tqdm import tqdm


CROSSREF_WORKS_URL = "https://api.crossref.org/works"
SCOPUS_SEARCH_URL = "https://api.elsevier.com/content/search/scopus"


def _get_crossref_headers():
    """Build CrossRef headers, optionally including polite-pool mailto contact."""
    mailto = os.getenv("CROSSREF_MAILTO", "").strip()
    if mailto:
        return {"User-Agent": f"crossref-scopus-doi-eid-pipeline/1.0 (mailto:{mailto})"}
    return {}


def _get_scopus_headers():
    """Load SCOPUS_API_KEY (or prompt via getpass) and build Elsevier headers."""
    api_key = os.getenv("SCOPUS_API_KEY", "").strip()
    while not api_key:
        api_key = getpass.getpass(
            "Enter your Elsevier Scopus API key (https://dev.elsevier.com): "
        ).strip()
        if not api_key:
            print("API key cannot be empty.")

    headers = {
        "X-ELS-APIKey": api_key,
        "Accept": "application/json",
    }
    inst_token = os.getenv("SCOPUS_INST_TOKEN", "").strip()
    if inst_token:
        headers["X-ELS-Insttoken"] = inst_token
    return headers


def _normalize_doi(raw_doi):
    """Strip common doi.org URL prefixes and surrounding whitespace."""
    doi = str(raw_doi).strip()
    for prefix in ("https://doi.org/", "http://doi.org/", "https://dx.doi.org/", "http://dx.doi.org/", "doi.org/"):
        if doi.lower().startswith(prefix):
            return doi[len(prefix) :].strip()
    return doi


def _prompt_io_paths(default_input, default_output, input_desc):
    """Prompt for input/output Excel paths, validating input and creating output dir."""
    input_path = (
        input(f"Enter path to {input_desc} [default: {default_input}]: ").strip()
        or default_input
    )
    if not os.path.isfile(input_path):
        print(f"Error: Input file not found: {input_path}")
        return None, None

    output_path = (
        input(f"Enter path to save output Excel file [default: {default_output}]: ").strip()
        or default_output
    )
    parent = os.path.dirname(output_path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    return input_path, output_path


def _read_excel_column(input_path, col_index):
    """Read non-header values from a 1-based column index in the active worksheet."""
    source_wb = load_workbook(input_path, read_only=True, data_only=True)
    try:
        source_ws = source_wb.active
        return [
            row[0]
            for row in source_ws.iter_rows(
                min_row=2, min_col=col_index, max_col=col_index, values_only=True
            )
        ]
    finally:
        source_wb.close()


def _save_excel_rows(output_path, headers, rows):
    """Write header and result rows to an Excel workbook."""
    output_wb = Workbook()
    output_ws = output_wb.active
    output_ws.append(headers)
    for row in rows:
        output_ws.append(row)
    output_wb.save(output_path)
    print(f"\nOutput saved to: {output_path}")


def main_menu():
    """Display the 3-stage CLI menu."""
    print("")
    print("===== CrossRef & Scopus DOI / EID Resolver =====")
    print(
        "1   Title -> CrossRef DOI (.xlsx with 3+ columns: Period, Lab, Titre in col C)"
    )
    print("2   DOI -> CrossRef Title verification (.xlsx with header 'DOI' in col A)")
    print("3   [API Key needed] DOI -> Scopus EID (.xlsx with header 'DOI' in col A)")


def function_1():
    """Query CrossRef REST API by publication title and save Title -> DOI workbook."""
    input_path, output_path = _prompt_io_paths(
        default_input="./data/titles_for_doi.xlsx",
        default_output="./output/output_dois.xlsx",
        input_desc="input Excel file with titles in column C",
    )
    if not input_path:
        return

    titles = _read_excel_column(input_path, col_index=3)
    headers = _get_crossref_headers()
    rows = []

    for title in tqdm(titles, desc="Processing titles", unit="title"):
        if not title:
            rows.append(["", ""])
            continue

        try:
            response = requests.get(
                CROSSREF_WORKS_URL,
                params={"query.bibliographic": title, "rows": 1},
                headers=headers,
                timeout=30,
            )
            response.raise_for_status()
            items = response.json().get("message", {}).get("items", [])
            doi = items[0].get("DOI", "DOI Not Found") if items else "DOI Not Found"
        except Exception as e:
            doi = f"Error: {e}"

        rows.append([title, doi])

    _save_excel_rows(output_path, ["Title", "DOI"], rows)


def function_2():
    """Fetch CrossRef article titles for each DOI to allow reverse title verification."""
    input_path, output_path = _prompt_io_paths(
        default_input="./data/doi_to_title.xlsx",
        default_output="./output/output_titles.xlsx",
        input_desc="input Excel file with DOIs in column A",
    )
    if not input_path:
        return

    dois = _read_excel_column(input_path, col_index=1)
    headers = _get_crossref_headers()
    rows = []

    for raw_doi in tqdm(dois, desc="Retrieving titles", unit="DOI"):
        if not raw_doi:
            rows.append(["", ""])
            continue

        doi = _normalize_doi(raw_doi)
        encoded_doi = urllib.parse.quote(doi, safe="")
        try:
            response = requests.get(
                f"{CROSSREF_WORKS_URL}/{encoded_doi}",
                headers=headers,
                timeout=30,
            )
            response.raise_for_status()
            titles_list = response.json().get("message", {}).get("title") or [
                "Title Not Found"
            ]
            title = titles_list[0]
        except Exception as e:
            title = f"Error: {e}"

        rows.append([f"doi.org/{doi}", title])

    _save_excel_rows(output_path, ["DOI", "Title"], rows)


def function_3():
    """Resolve Scopus EIDs from DOIs via the Elsevier Scopus Search API."""
    headers = _get_scopus_headers()
    input_path, output_path = _prompt_io_paths(
        default_input="./data/doi_to_eid.xlsx",
        default_output="./output/output_eids.xlsx",
        input_desc="input Excel file with DOIs in column A",
    )
    if not input_path:
        return

    dois = _read_excel_column(input_path, col_index=1)
    rows = []

    for raw_doi in tqdm(dois, desc="Retrieving Scopus EIDs", unit="DOI"):
        if not raw_doi:
            rows.append(["", ""])
            continue

        doi = _normalize_doi(raw_doi)
        try:
            response = requests.get(
                SCOPUS_SEARCH_URL,
                params={"query": f"DOI({doi})"},
                headers=headers,
                timeout=30,
            )
            response.raise_for_status()
            entries = response.json().get("search-results", {}).get("entry", [])
            eid = entries[0].get("eid", "EID Not Found") if entries else "EID Not Found"
        except Exception as e:
            eid = f"Error: {e}"

        rows.append([f"doi.org/{doi}", eid])

    _save_excel_rows(output_path, ["DOI", "Scopus EID"], rows)


def main():
    """Run the interactive DOI & EID resolution CLI."""
    actions = {
        "1": function_1,
        "2": function_2,
        "3": function_3,
    }
    while True:
        main_menu()
        user_selection = input(
            'Select the function to run (1, 2, 3, or type "exit" to quit): '
        ).strip()

        if user_selection.lower() == "exit":
            print("Exiting the program. Goodbye!")
            break
        action = actions.get(user_selection)
        if action:
            action()
        else:
            print("Invalid selection. Please select 1, 2, 3, or type 'exit' to quit.")


if __name__ == "__main__":
    main()
