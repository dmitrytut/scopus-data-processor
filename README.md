# Scopus Data Processor

A web application for processing Scopus export data for the given Affiliation. Automatically identifies new articles, extracts affiliated authors, and maps them to departments.

🌐 **[Try Online Version](https://scopus-khazar.streamlit.app/)**

## Features

- ✓ **Duplicate detection** by DOI and EID, or by exact title confirmed by authors and journal
- ✓ **Manual review** of ambiguous pairs, with a downloadable report explaining every article
- ✓ **United enrichment** - fills missing DOI and EID in a copy of your United file
- ✓ **Smart filtering** by year and title keywords
- ✓ **Author extraction** - identifies affiliated authors from co-authored papers
- ✓ **Department mapping** - auto-assigns departments based on author database
- ✓ **Excel export** with visual highlighting for manual review items
- ✓ **Cross-platform** - works on Windows, macOS, and Linux

## Quick Start

### Prerequisites

- Python 3.9 or higher

### Installation & Launch

1. **Install dependencies:**
   ```bash
   # Windows
   pip install -r requirements.txt

   # macOS/Linux
   pip3 install -r requirements.txt
   ```

2. **Run the application:**
   ```bash
   # Windows - double-click or run
   run_app.bat

   # macOS/Linux
   ./run_app.sh

   # Or directly with streamlit
   streamlit run app.py
   ```

3. **Access the app** - opens automatically at `http://localhost:8501`

## Usage

1. **Upload files** in the sidebar:
   - Scopus Export file (source data)
   - United database file (existing articles)

2. **Configure settings:**
   - Year filter (single or multiple years)
   - Title exclusion keywords (e.g., "Correction", "Erratum")
   - Fuzzy matching threshold: how similar titles must be to be offered for manual review (default: 90%)

3. **Process data** - click "Process Data" button. After changing files or settings, click it again

4. **Decide on ambiguous pairs** in "Manual Review": `Same publication` or `Different publications`

5. **Download results**
   - Excel file with new articles and highlighted cells requiring manual review
   - Report: statistics, status and reason for every Scopus article, reviewed pairs with your decisions
   - "Prepare United Copy": your United file with DOI and EID filled in

Undecided articles are **not** in the Excel file. The app shows how many are left. Decisions are kept only until you change files or settings, process again or close the page. The report keeps a copy.

## How Duplicates Are Found

Year filters apply only to Scopus articles. Each article is compared with the whole United file and with the other Scopus articles that passed the year, title and affiliation filters.

| Match | Result |
|---|---|
| Same DOI or EID | Duplicate |
| Same title, authors and journal, years at most 1 apart | Duplicate |
| Same DOI or EID, but the other identifier, title, authors, volume, issue, page or article number contradicts it | Manual review |
| Same title, but different DOI/EID, volume, issue, page or article number, years more than 1 apart, or authors or journal not confirmed | Manual review |
| Same title, but the article also matches records that contradict each other, for example with different DOI | Manual review |
| Similar title (above the threshold), years at most 1 apart, no DOI/EID to compare | Manual review |
| Similar title, different DOI/EID | New article, noted in the report |

- Titles are compared without case, punctuation and spacing.
- Missing data is not a contradiction. If DOI, EID and title all match, other differences are ignored.
- Authors are confirmed when at least half of the longer author list matches by Scopus author ID or surname.
- Short titles (up to 5 words, such as "Editorial") also need the same article number, or the same volume and issue.
- Similar titles with different DOI/EID still go to manual review if authors, journal and page or article number match.

## United Enrichment

- The original file is never changed. Only empty DOI and EID cells are filled, using the whole Scopus file regardless of filters.
- New `DOI` and `EID` columns are added right after the last header, S and T in the standard United sheet, so rows from the results file can be pasted as is.
- Cells that already contain other text are left unchanged and counted in a warning.
- If a publication is entered in United twice, both rows get the same DOI and EID. The report lists both row numbers.
- Sheets, filters, hidden rows, cell formatting and formulas are kept. Printer settings and other data Excel stores outside the sheets may not be. Excel recalculates formulas when it opens the copy.

## File Requirements

CSV files must be in UTF-8 and may be separated by commas, semicolons or tabs. The old .xls format is not supported. A file may have only one DOI and one EID column.

### Scopus Export File
- **Format:** Excel (.xlsx) or CSV
- **Required columns:** Author full names, Authors with affiliations, Title, Year
- **Recommended:** DOI, EID, Authors, Source title, Volume, Issue, Art. No., Page start
- **Note:** Department information is automatically extracted from the "Authors with affiliations" column

### United Database File
- **Format:** Excel (.xlsx) or CSV
- **Required columns:** Title, Year
- **Recommended:** Authors, Author full names, Source title, DOI, EID. Without them more articles need manual review
- **Sheet name:** Configurable (default: "Last")

## Output

The application produces an Excel file with:
- Only NEW articles (not found in United database and not repeated in Scopus)
- Only articles with affiliated authors
- Automatic department extraction from affiliation data
- Yellow highlighting for articles where department could not be extracted
- `DOI` and `EID` after `Quartil` (columns S and T), left blank when unavailable in Scopus

## Tech Stack

- **[Streamlit](https://streamlit.io/)** - Web interface
- **[pandas](https://pandas.pydata.org/)** - Data processing
- **[fuzzywuzzy](https://github.com/seatgeek/fuzzywuzzy)** - Fuzzy string matching
- **[openpyxl](https://openpyxl.readthedocs.io/)** - Excel file handling

## Project Structure

```
./
jupyter/scopus_processor.ipynb      # Original Jupyter notebook
app.py                              # Main Streamlit application
matching.py                         # Rules for comparing publications
utils.py                            # Data processing functions
test_*.py                           # Tests, run with: python -m unittest
config.py                           # Default configuration
requirements.txt                    # Python dependencies
run_app.bat                         # Windows launcher
run_app.sh                          # macOS/Linux launcher
README.md                           # This file
```

## Alternative: Jupyter Notebook

For users familiar with Python, the original Jupyter notebook is available in `scopus_processor.ipynb`. It keeps the original fuzzy matching: it has no manual review, report or United enrichment, and can drop new articles with similar titles.

Run with:
```bash
jupyter notebook ./jupyter/scopus_processor.ipynb
```