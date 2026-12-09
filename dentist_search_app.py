"""Dentist search: browse the per-state NPPES dental files.

Run with:  streamlit run dentist_search_app.py
"""

from pathlib import Path

import pandas as pd
import streamlit as st

# The data folder sits beside this script's folder (NPPES-Scripts), not inside it.
DATA_DIR = Path(__file__).resolve().parent.parent / "Dentists by State"

FIRST_NAME = "Provider First Name"
LAST_NAME = "Provider Last Name (Legal Name)"
ORG_NAME = "Provider Organization Name (Legal Business Name)"
SPECIALTY_COLS = [f"Specialty {i}" for i in range(1, 6)]

# Columns in the default view, with shorter headings.
SUMMARY_COLS = {
    "NPI": "NPI",
    FIRST_NAME: "First Name",
    LAST_NAME: "Last Name",
    "Provider Credential Text": "Credential",
    ORG_NAME: "Organization",
    "Specialties": "Specialties",
    "Practice Address": "Address",
    "Practice Address2": "Address 2",
    "Practice Address City": "City",
    "Practice Address State": "State",
    "Practice Address ZipCode": "ZIP",
    "Practice Address County": "County",
    "Practice Address Telephone": "Phone",
}

STATE_NAMES = {
    "AK": "Alaska", "AL": "Alabama", "AR": "Arkansas", "AZ": "Arizona",
    "CA": "California", "CO": "Colorado", "CT": "Connecticut",
    "DC": "District of Columbia", "DE": "Delaware", "FL": "Florida",
    "GA": "Georgia", "HI": "Hawaii", "IA": "Iowa", "ID": "Idaho",
    "IL": "Illinois", "IN": "Indiana", "KS": "Kansas", "KY": "Kentucky",
    "LA": "Louisiana", "MA": "Massachusetts", "MD": "Maryland", "ME": "Maine",
    "MI": "Michigan", "MN": "Minnesota", "MO": "Missouri", "MS": "Mississippi",
    "MT": "Montana", "NC": "North Carolina", "ND": "North Dakota",
    "NE": "Nebraska", "NH": "New Hampshire", "NJ": "New Jersey",
    "NM": "New Mexico", "NV": "Nevada", "NY": "New York", "OH": "Ohio",
    "OK": "Oklahoma", "OR": "Oregon", "PA": "Pennsylvania",
    "RI": "Rhode Island", "SC": "South Carolina", "SD": "South Dakota",
    "TN": "Tennessee", "TX": "Texas", "UT": "Utah", "VA": "Virginia",
    "VT": "Vermont", "WA": "Washington", "WI": "Wisconsin",
    "WV": "West Virginia", "WY": "Wyoming",
}


def find_state_files() -> dict[str, Path]:
    """Map state code -> CSV path, e.g. NPPES_FL_Dental_filtered.csv -> FL."""
    files = DATA_DIR.glob("NPPES_*_Dental_filtered.csv")
    return {path.name.split("_")[1]: path for path in files}


@st.cache_data(show_spinner="Loading providers...", max_entries=10)
def load_state(path: Path, modified: float) -> pd.DataFrame:
    """Load one state. `modified` refreshes the cache when the file changes."""
    # Read everything as text so ZIP codes keep their leading zeros.
    return pd.read_csv(path, dtype=str, keep_default_na=False)


def search(
    df: pd.DataFrame,
    specialties: list[str],
    first_name: str,
    last_name: str,
    include_orgs: bool,
) -> pd.DataFrame:
    mask = pd.Series(True, index=df.index)
    if not include_orgs:
        mask &= df[LAST_NAME] != ""
    if specialties:
        mask &= df[SPECIALTY_COLS].isin(specialties).any(axis=1)
    for column, text in ((FIRST_NAME, first_name), (LAST_NAME, last_name)):
        if text.strip():
            # Names in the source files are upper case.
            mask &= df[column].str.contains(text.strip().upper(), regex=False)
    return df[mask].sort_values([LAST_NAME, FIRST_NAME, ORG_NAME])


def summarize(df: pd.DataFrame) -> pd.DataFrame:
    """Keep the key columns and combine the five specialty columns into one."""
    specialties = [
        "; ".join(dict.fromkeys(value for value in row if value))
        for row in df[SPECIALTY_COLS].itertuples(index=False, name=None)
    ]
    return df.assign(Specialties=specialties)[list(SUMMARY_COLS)].rename(
        columns=SUMMARY_COLS
    )


st.set_page_config(page_title="Dentist Search", page_icon="🦷", layout="wide")
st.title("Dentist Search")

state_files = find_state_files()
if not state_files:
    st.error(f"No state files found in {DATA_DIR}")
    st.stop()

with st.sidebar:
    st.header("Filters")
    state = st.selectbox(
        "State",
        sorted(state_files, key=lambda code: STATE_NAMES.get(code, code)),
        index=None,
        format_func=lambda code: STATE_NAMES.get(code, code),
        placeholder="Choose a state",
    )

if state is None:
    st.info("Choose a state in the sidebar to start.")
    st.stop()

path = state_files[state]
providers = load_state(path, path.stat().st_mtime)
specialty_options = sorted(set(providers[SPECIALTY_COLS].to_numpy().ravel()) - {""})

# Keep chosen specialties when the state changes, if the new state has them.
st.session_state["specialties"] = [
    s for s in st.session_state.get("specialties", []) if s in specialty_options
]

with st.sidebar:
    specialties = st.multiselect(
        "Specialty",
        specialty_options,
        key="specialties",
        placeholder="All specialties",
        help="Matches any of a provider's listed specialties (up to five).",
    )
    first_name = st.text_input("First name", help="Partial names work.")
    last_name = st.text_input("Last name", help="Partial names work.")
    include_orgs = st.checkbox(
        "Include organizations",
        help="Practices and other organizations have no provider first or last "
        "name, so a name search always leaves them out.",
    )
    all_columns = st.checkbox(
        "Show all columns", help="Applies to the table and the CSV download."
    )

matches = search(providers, specialties, first_name, last_name, include_orgs)

if matches.empty:
    st.warning("No providers match these filters. Try a shorter name or fewer filters.")
    st.stop()

results = matches if all_columns else summarize(matches)
if not all_columns and not include_orgs:
    results = results.drop(columns="Organization")  # always blank for individuals

count_col, download_col = st.columns([3, 1], vertical_alignment="center")
noun = "result" if len(results) == 1 else "results"
count_col.subheader(f"{len(results):,} {noun} in {STATE_NAMES.get(state, state)}")
download_col.download_button(
    "Download CSV",
    # Passing a function means the CSV is only built when the button is clicked.
    data=lambda: results.to_csv(index=False).encode("utf-8"),
    file_name=f"dentists_{state}.csv",
    mime="text/csv",
    on_click="ignore",
    type="primary",
    width="stretch",
)
st.dataframe(results, hide_index=True, width="stretch", height=650)
