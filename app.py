"""
Streamlit application for processing Scopus data
"""
import streamlit as st
from datetime import datetime
import io
import os

from config import (
    DEFAULT_FUZZY_MATCH_THRESHOLD,
    AFFILIATION_KEYWORDS,
    AFFILIATION_EXCLUDE_KEYWORDS,
    DEFAULT_TITLE_EXCLUDE_KEYWORDS,
    HIGHLIGHT_COLOR_MULTIPLE_DEPTS,
    DEFAULT_UNITED_SHEET_NAME
)
from utils import (
    DIFFERENT,
    SAME,
    build_results,
    enrich_united,
    export_report,
    export_to_excel_with_highlighting,
    process_scopus_data,
    read_table
)

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


# Page configuration
st.set_page_config(
    page_title="Scopus Data Processor",
    page_icon="📊",
    layout="wide"
)

# Header
st.title("📊 Scopus Data Processor")
st.markdown("---")

# Initialize session state
if 'analysis' not in st.session_state:
    st.session_state.analysis = None  # result of the last run
    st.session_state.inputs = None  # files and settings of that run
    st.session_state.run = 0
    st.session_state.enriched = None

# ============== SIDEBAR ==============
with st.sidebar:
    # Process button
    process_button = st.button(
        "🚀 Process Data",
        type="primary",
        use_container_width=True
    )

    st.markdown("---")

    st.header("⚙️ Settings")

    st.subheader("📁 File Upload")

    # Scopus file upload
    scopus_file = st.file_uploader(
        "Scopus Export File",
        type=['xlsx', 'csv'],
        help="Upload Scopus export file. Formats: xlsx, csv (UTF-8)"
    )

    # United file upload
    united_file = st.file_uploader(
        "United Database File",
        type=['xlsx', 'csv'],
        help="Upload file with existing articles. Formats: xlsx, csv (UTF-8)"
    )

    # United sheet name
    united_sheet_name = st.text_input(
        "Sheet Name in United File",
        value=DEFAULT_UNITED_SHEET_NAME,
        help="Specify the sheet name to read from United file"
    )

    st.markdown("---")
    st.subheader("🔧 Processing Parameters")

    # Affiliation search settings
    affiliation_keywords = []
    affiliation_keywords_text = st.text_area(
        "Affiliation Keywords (one per line)",
        value='\n'.join(AFFILIATION_KEYWORDS),
        height=100,
        help="Only authors from these affiliations will be included in the `Authors` column"
    )

    if affiliation_keywords_text.strip():
        affiliation_keywords = [
            line.strip() for line in affiliation_keywords_text.split('\n')
            if line.strip()
        ]

    # Affiliation exclusion settings
    affiliation_exclude_keywords = []
    affiliation_exclude_keywords_text = st.text_area(
        "Affiliation Exclusion Keywords (one per line)",
        value='\n'.join(AFFILIATION_EXCLUDE_KEYWORDS),
        height=100,
        help="Authors from affiliations containing these keywords will be EXCLUDED from results"
    )

    if affiliation_exclude_keywords_text.strip():
        affiliation_exclude_keywords = [
            line.strip() for line in affiliation_exclude_keywords_text.split('\n')
            if line.strip()
        ]

    # Year filtering
    st.markdown("**Year Filtering**")
    year_filter_enabled = st.checkbox("Enable year filtering", value=True)

    selected_years = None
    if year_filter_enabled:
        # Get year range for selection
        current_year = datetime.now().year
        year_options = list(range(2015, current_year + 2))

        selected_years = st.multiselect(
            "Select Year(s)",
            options=year_options,
            default=[current_year],
            help="Select one or more years to filter"
        )

        # Convert to appropriate format
        if selected_years:
            if len(selected_years) == 1:
                selected_years = selected_years[0]
            # otherwise keep as list

    # Title filtering
    st.markdown("**Title Exclusion**")
    title_filter_enabled = st.checkbox(
        "Exclude articles with specific substrings",
        value=True
    )

    title_exclude_keywords = []
    if title_filter_enabled:
        title_exclude_text = st.text_area(
            "Substrings to Exclude (one per line)",
            value='\n'.join(DEFAULT_TITLE_EXCLUDE_KEYWORDS),
            height=100,
            help="Articles containing these substrings in Title will be excluded"
        )

        if title_exclude_text.strip():
            title_exclude_keywords = [
                line.strip() for line in title_exclude_text.split('\n')
                if line.strip()
            ]

    # Fuzzy matching threshold
    fuzzy_threshold = st.slider(
        "Fuzzy Matching Threshold (%)",
        min_value=80,
        max_value=100,
        value=DEFAULT_FUZZY_MATCH_THRESHOLD,
        help="Articles with titles at least this similar are offered for manual review. "
             "Similarity alone never excludes an article"
    )

# A result is shown only for the files and settings it was made from
inputs = (
    scopus_file and scopus_file.file_id,
    united_file and united_file.file_id,
    united_sheet_name,
    affiliation_keywords,
    affiliation_exclude_keywords,
    selected_years,
    title_exclude_keywords,
    fuzzy_threshold
)

# ============== MAIN AREA ==============

# Check if all files are uploaded
if process_button:
    st.session_state.analysis = None
    if not scopus_file:
        st.error("❌ Please upload Scopus Export file")
    elif not united_file:
        st.error("❌ Please upload United database file")
    elif selected_years == []:
        st.error("❌ Please select at least one year or disable year filtering")
    else:
        # Load data
        with st.spinner("📂 Loading files..."):
            try:
                df_scopus = read_table(
                    scopus_file,
                    required=['Title', 'Year', 'Authors with affiliations', 'Author full names']
                )
                df_united = read_table(united_file, required=['Title', 'Year'], sheet_name=united_sheet_name)

                st.success(f"✅ Files loaded successfully")
                st.info(f"📊 Scopus: {len(df_scopus)} articles | United: {len(df_united)} articles")

            except Exception as e:
                st.error(f"❌ Error loading files: {str(e)}")
                st.stop()

        # Process data
        with st.spinner("⚙️ Processing data..."):
            try:
                st.session_state.analysis = process_scopus_data(
                    df_scopus,
                    df_united,
                    threshold=fuzzy_threshold,
                    year=selected_years,
                    title_exclude_keywords=title_exclude_keywords,
                    affiliation_keywords=affiliation_keywords,
                    affiliation_exclude_keywords=affiliation_exclude_keywords
                )

                st.session_state.inputs = inputs
                st.session_state.run += 1
                st.session_state.enriched = None

            except Exception as e:
                st.error(f"❌ Error processing data: {str(e)}")
                st.stop()

# Display results
analysis = st.session_state.analysis
if analysis is not None and st.session_state.inputs == inputs:
    st.markdown("---")
    st.header("📈 Processing Results")
    statistics = st.container()

    # Ambiguous pairs: decisions are applied immediately
    pairs = analysis['pairs']
    if len(pairs) > 0:
        st.markdown("---")
        st.subheader("🔍 Manual Review")
        st.markdown(
            f"Choose **{SAME}** to exclude the article as a duplicate or **{DIFFERENT}** to keep it as new. "
            "An article with several pairs is new only if every pair is different."
        )
        pairs = st.data_editor(
            pairs,
            key=f"decisions_{st.session_state.run}",
            column_config={'Decision': st.column_config.SelectboxColumn(options=[SAME, DIFFERENT], width='medium')},
            disabled=[column for column in pairs.columns if column != 'Decision'],
            hide_index=True,
            use_container_width=True
        )
    decisions = pairs['Decision'].fillna('').tolist()
    result_df, stats, report_df = build_results(analysis, decisions)

    # Statistics in columns
    with statistics:
        col1, col2, col3, col4, col5 = st.columns(5)

        with col1:
            st.metric("Source Articles (Scopus)", stats['original_scopus_count'])
            if stats['after_year_filter_scopus'] != stats['original_scopus_count']:
                st.caption(f"After year filter: {stats['after_year_filter_scopus']}")

        with col2:
            st.metric("With Affiliated Authors", stats['affiliated_articles'])
            if stats['no_affiliated_authors'] > 0:
                st.caption(f"Without affiliated authors: {stats['no_affiliated_authors']}")

        with col3:
            st.metric("Duplicates", stats['duplicates_united'] + stats['duplicates_scopus'])
            st.caption(f"In United: {stats['duplicates_united']}, repeated in Scopus: {stats['duplicates_scopus']}")

        with col4:
            st.metric("Need a Decision", stats['needs_review'])
            st.caption("Not in the Excel file until decided")

        with col5:
            st.metric("New Articles Found", stats['new_articles'])
            st.caption(f"Department not found: {stats['highlighted_depts']}")

        # Additional statistics
        if stats['excluded_by_title'] > 0:
            st.info(f"📌 Excluded by Title: {stats['excluded_by_title']} articles")
        if stats['similar_but_new'] > 0:
            st.info(
                f"📌 New articles with a title similar to another one but a different DOI or EID: "
                f"{stats['similar_but_new']}. See the Reason column in the report"
            )

        excluded_df = report_df[~report_df['Status'].isin(['New', 'Needs review'])]
        with st.expander(f"🚫 Excluded articles and reasons ({len(excluded_df)})"):
            st.dataframe(excluded_df, hide_index=True, use_container_width=True)

    st.markdown("---")

    # Preview results
    st.subheader("👀 Preview")
    st.dataframe(
        result_df.drop(columns=['_highlight', '_highlight_reason'], errors='ignore').head(10),
        use_container_width=True
    )

    st.caption(f"Showing first 10 of {len(result_df)} rows")

    # Export to Excel
    st.markdown("---")
    st.subheader("💾 Download Results")

    # Generate filename
    current_date = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')

    if selected_years:
        if isinstance(selected_years, int):
            year_str = str(selected_years)
        else:
            year_str = '-'.join(map(str, sorted(selected_years)))
    else:
        year_str = 'all_years'

    output_filename = f"new_articles_{year_str}_{current_date}.xlsx"

    if stats['needs_review'] > 0:
        st.warning(
            f"⚠️ {stats['needs_review']} articles need a decision in Manual Review. "
            "They are not in the Excel file, the report lists them"
        )

    if len(result_df) > 0:
        # Create Excel file in memory
        output_buffer = io.BytesIO()
        export_to_excel_with_highlighting(
            result_df,
            output_buffer,
            highlight_color=HIGHLIGHT_COLOR_MULTIPLE_DEPTS
        )

        # Download button
        st.download_button(
            label="📥 Download Excel with Results",
            type="primary",
            data=output_buffer.getvalue(),
            file_name=output_filename,
            mime=XLSX_MIME,
            use_container_width=True
        )

        st.success("✅ File ready for download!")
        st.info("💡 Yellow highlighted cells in 'Departament' column require manual review")
    else:
        st.info("ℹ️ No new articles to add to United, so there is no Excel file. The report explains every article")

    st.download_button(
        label="📋 Download Report",
        data=export_report(report_df, pairs, stats),
        file_name=f"report_{year_str}_{current_date}.xlsx",
        mime=XLSX_MIME,
        use_container_width=True
    )

    # Copy of United with identifiers
    st.markdown("---")
    st.subheader("🔗 United with DOI and EID")
    st.markdown(
        "Fills empty DOI and EID in a copy of your United file for confident matches and pairs marked as "
        f"**{SAME}**. Uses the whole Scopus file regardless of filters. The original file is not changed."
    )
    if st.button("Prepare United Copy", use_container_width=True):
        with st.spinner("⚙️ Filling DOI and EID..."):
            try:
                st.session_state.enriched = (
                    decisions,
                    *enrich_united(united_file.getvalue(), united_file.name, united_sheet_name, analysis, decisions)
                )
            except Exception as e:
                st.error(f"❌ Error preparing United copy: {str(e)}")
                st.stop()

    if st.session_state.enriched and st.session_state.enriched[0] == decisions:
        _, united_copy, filled = st.session_state.enriched
        name, extension = os.path.splitext(united_file.name)
        st.success(f"✅ Filled: DOI {filled['DOI']}, EID {filled['EID']}")
        if filled['skipped'] > 0:
            st.warning(f"⚠️ {filled['skipped']} cells already contain other text and were left unchanged")
        st.download_button(
            label="📥 Download United Copy",
            data=united_copy,
            file_name=f"{name}_with_DOI_EID{extension}",
            mime="text/csv" if extension.lower() == '.csv' else XLSX_MIME,
            use_container_width=True
        )

else:
    if analysis is not None:
        st.warning("⚠️ Files or settings have changed. Click 'Process Data' to get a new result")

    # Instructions if not yet processed
    st.info("👈 Upload files and configure settings in the sidebar, then click 'Process Data'")

    st.markdown("### 📖 Instructions")
    st.markdown("""
    1. **Upload files:**
       - Scopus Export (source data from Scopus)
       - United database (existing articles)

    2. **Configure parameters:**
       - Affiliation keywords (which institutions to search for)
       - Affiliation exclusion keywords (optional - to filter out specific affiliations)
       - Year filter (optional)
       - Title exclusion keywords (Correction, Erratum, etc.)
       - Fuzzy Matching threshold (which similar titles to review manually)

    3. **Click 'Process Data'**

    4. **Decide on ambiguous pairs** in Manual Review

    5. **Download results** in Excel format, the report and a United copy with DOI and EID

    **Output:**
    - New articles (not found in United database)
    - Only articles with affiliated authors
    - Automatic department extraction from affiliation data
    - Yellow highlighting for articles where department could not be extracted
    """)
