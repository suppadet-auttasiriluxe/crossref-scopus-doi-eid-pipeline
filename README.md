# CrossRef & Scopus DOI / EID Resolution Pipeline

![Python](https://img.shields.io/badge/Python-3.11%2B-blue)
![APIs](https://img.shields.io/badge/APIs-CrossRef%20%2B%20Scopus-orange)
![License](https://img.shields.io/badge/License-MIT-brightgreen)
![Purpose](https://img.shields.io/badge/Purpose-Research%20Replicability-purple)

A lightweight Python CLI utility using the **CrossRef REST API** and **Elsevier Scopus Search API** to resolve publication titles into DOIs, verify candidate DOIs via reverse title lookup, and retrieve authoritative **Scopus EIDs** from Excel spreadsheets.

---

## Overview & Research Context

Developed between April and May 2025 during a **Research Assistantship at the University of Turin** in collaboration with **Fazliddin Shermatov**. The script supported bibliographic verification for **575 publications** (`2019–2024`) listed as acknowledging the **University of Strasbourg High Performance Computing (HPC)** facility.

### Scope & Data Notice
- **Code Only**: No institutional `.xlsx` publication lists, API keys, or local paths are stored in this repository.
- **Credentials**: Stages `1` and `2` use the open CrossRef API (no key required); Stage `3` requires an Elsevier Scopus API key via `SCOPUS_API_KEY` ([dev.elsevier.com](https://dev.elsevier.com/sc_apis.html)).

---

## 3-Stage Verification Workflow

[`src/doi_eid_resolver.py`](src/doi_eid_resolver.py) exposes three interactive stages designed around automated lookup plus human-in-the-loop title verification:

| Stage | Purpose | Input Excel Schema | Output Excel Schema |
|---|---|---|---|
| **1** | **Title -> CrossRef DOI** | 3+ columns (`Période de publication`, `Laboratoire`, `Titre` in col C) | `Title, DOI` |
| **2** | **DOI -> Reverse Title Check** | Column A with header `DOI` | `DOI, Title` (used to verify title similarity vs. source list) |
| **3** | **DOI -> Scopus EID** *(API key required)* | Column A with header `DOI` | `DOI, Scopus EID` |

---

## Empirical Results & Source-Data Findings

Across two collection waves covering **575 publications** (`2019–2023` initial delivery + `2023–2024` update), combining webpage-extracted links, CrossRef API resolution, manual checks, and Scopus API lookups yielded:

| Metric | Batch 1 (`2019–2023`) | Batch 2 (`2023–2024`) | Combined Total (`2019–2024`) |
|---|---:|---:|---:|
| **Total webpage entries** | `452` *(website claimed 453)* | `123` | `575` *(website claimed 576)* |
| **Entries with any identifier** *(DOI, HAL, slide PDF)* | `436` (`16` missing) | `115` (`8` missing) | `551` (`24` missing) |
| **Unique identifiers** *(duplicates retained in sheet)* | `344` (`92` duplicates) | `105` (`10` duplicates) | `449` (`102` duplicates) |
| **Unique entries with DOIs** | `328` (`16` non-DOI) | `99` (`6` non-DOI) | `427` (`22` non-DOI) |
| **Scopus EIDs retrieved** | `306` | `92` *(91 from DOIs + 1 non-DOI)* | `398` |

![DOI and Scopus EID Resolution Funnel (Batch 1: 2019–2023)](docs/images/doi_eid_resolution_funnel.png)

### Related Application: Rejected-to-Published Papers Metadata Verification (105 Records)

In June 2025, the same CrossRef-verification + Scopus export workflow was applied (with **Prof. Cornelia Lawson**, **Prof. Aldo Geuna**, **Eliana Diodati**, and **Daniel Fernando De Souza**) to audit **`105` DOIs** traced from **`520` historical manuscript submissions (`2008–2023`)**:
- **CrossRef API Verification & Deduplication**: Verified all `105` DOIs against publication titles, identifying **`9` duplicates** (`96` unique underlying publications — including year/title updates, author-order revisions, and identical duplicates) plus **`1` DOI** published in two separate book series (`97` total Scopus records).
- **Complete Scopus Export Safeguards**: Exported full Scopus metadata (columns `H:BA`), disambiguating multi-chapter book matches (`10.1142/9874` -> `EID 2-s2.0-85019926011`) and verifying maximum cell length (`22,093` characters for cited references, safely beneath Excel's `32,767`-character cell limit).

### Key Source-Data Pitfalls Documented During Verification
1. **Stale or Mismatched Webpage Titles**: Several entries on the source webpage listed inaccurate or duplicated titles that differed from the authoritative title registered under their own linked DOI (for example, `10.1002/chem.202304126` and `10.1101/2023.11.29.569169` shared identical mismatched webpage titles despite pointing to distinct articles acknowledging the HPC facility). Downstream analyses should rely on titles fetched via **DOI / Scopus EID** rather than raw scraped webpage titles.
2. **Retroactive Title Removals**: During the May 2025 webpage update, `20` earlier (`2022–2023`) records lost their `Titre` text on the source site while remaining intact in prior exports.
3. **Near-Duplicate Title Variants**: Multiple records shared the same underlying DOI (e.g., `10.1103/PhysRevB.103.094204` appearing 5 times with slight chemical formula/title wording variations), requiring downstream DOI-level deduplication.

---

## Setup & Usage

### Prerequisites
- **Python 3.11+**
- Optional Elsevier Scopus API key for Stage `3` (`SCOPUS_API_KEY`; see [`.env.example`](.env.example))

### Installation

```bash
git clone https://github.com/suppadet-auttasiriluxe/crossref-scopus-doi-eid-pipeline.git
cd crossref-scopus-doi-eid-pipeline
pip install -r requirements.txt
```

### Running the Resolver

```bash
python src/doi_eid_resolver.py
```

Follow the interactive menu (`1`, `2`, `3`, or `exit`). You can optionally export `SCOPUS_API_KEY` and `CROSSREF_MAILTO` beforehand (recommended for CrossRef's polite API pool).

---

## Repository Structure

```text
├── src/
│   └── doi_eid_resolver.py   # 3-stage CrossRef DOI & Scopus EID CLI utility
├── docs/
│   └── images/
│       └── doi_eid_resolution_funnel.png  # Batch 1 publication resolution funnel (452 -> 306 EIDs)
├── .env.example              # Template for SCOPUS_API_KEY, SCOPUS_INST_TOKEN & CROSSREF_MAILTO
├── .gitignore                # Excludes .env, .xlsx/.csv datasets & Python caches
├── LICENSE                   # MIT License
├── requirements.txt          # Python dependencies (requests, openpyxl, tqdm)
└── README.md
```

---

## Attribution & License

- **Author**: Suppadet Auttasiriluxe
- **Research Context**: Research Assistantship, University of Turin — Collaborating with **Fazliddin Shermatov**
- **License**: MIT License — see [`LICENSE`](LICENSE) for details.
