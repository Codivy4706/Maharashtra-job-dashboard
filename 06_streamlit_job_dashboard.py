import os
import zipfile
import xml.etree.ElementTree as ET
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Maharashtra Campus & Off-Campus Job Finder",
    layout="wide",
)

JOBS_FILE = "output/05_maharashtra_jobs_dashboard_data.xlsx"
COMPANIES_FALLBACK_FILE = "03_maharashtra_companies_with_linkedin_urls.xlsx"


def load_excel_safe(filepath: str) -> pd.DataFrame:
    try:
        return pd.read_excel(filepath)
    except ValueError:
        with zipfile.ZipFile(filepath, "r") as z:
            shared_strings = []
            if "xl/sharedStrings.xml" in z.namelist():
                ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
                for si in ss_root.findall("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si"):
                    text = "".join(
                        t.text or ""
                        for t in si.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")
                    )
                    shared_strings.append(text)
            s_root = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
            rows = []
            for row in s_root.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row"):
                r_vals = {}
                for c in row.findall("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c"):
                    ref = c.attrib.get("r", "")
                    col = "".join(ch for ch in ref if ch.isalpha())
                    t = c.attrib.get("t", "")
                    v_el = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")
                    val = v_el.text if v_el is not None else None
                    if t == "s" and val is not None:
                        val = shared_strings[int(val)]
                    elif t == "inlineStr":
                        is_el = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}is")
                        val = (
                            "".join(tx.text or "" for tx in is_el.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t"))
                            if is_el is not None
                            else None
                        )
                    r_vals[col] = val
                rows.append(r_vals)
        headers_map = rows[0]
        col_letters = sorted(headers_map.keys())
        columns = [headers_map[c] for c in col_letters]
        data = [[r.get(c, None) for c in col_letters] for r in rows[1:]]
        return pd.DataFrame(data, columns=columns)


@st.cache_data
def load_data():
    if os.path.exists(JOBS_FILE):
        return load_excel_safe(JOBS_FILE).fillna(""), "Scraped Live Jobs (05_maharashtra_jobs_dashboard_data.xlsx)"
    elif os.path.exists(COMPANIES_FALLBACK_FILE):
        raw = load_excel_safe(COMPANIES_FALLBACK_FILE).fillna("")
        # Preview mapping from company sheet before job scraping finishes
        mapped = pd.DataFrame({
            "Name": raw["Company_Name"],
            "Contact": raw["Contact_Phone"],
            "Email": raw["Extracted_Emails"],
            "Posts / Req": raw["Search_Bucket"],
            "Program": raw["Search_Bucket"].apply(
                lambda x: "BBA" if any(k in str(x).lower() for k in ["marketing", "finance", "hr", "management"]) else "B.Tech"
            ),
            "Specialization": raw["Search_Bucket"],
            "Keyword": raw["District"],
            "Place (Maharashtra)": raw["District"],
            "Remote / Offline": "Offline (On-site)",
            "For Batch": "2026 / 2027",
            "Job Type": "Full-time / Internship",
            "Apply URL": raw["LinkedIn_Company_URL"],
        })
        return mapped, "Company Directory Preview (Run 04_fast_id_and_job_scraper.py to populate live job roles)"
    return pd.DataFrame(), "No data file found"


df, data_source_label = load_data()

st.title("Maharashtra Hiring & Outreach Dashboard")
st.caption(f"Data Source: **{data_source_label}**")

if df.empty:
    st.error("Place `05_maharashtra_jobs_dashboard_data.xlsx` in the same directory and reload.")
    st.stop()

# ==========================================
# CASCADING FILTER BAR (MATCHING NOTEBOOK FLOW)
# Program -> Specialization -> Internship/Placement -> Place -> Remote/Offline -> Batch
# ==========================================
st.markdown("Filter Opportunities")
col1, col2, col3, col4, col5, col6 = st.columns(6)

with col1:
    programs = ["All"] + sorted([p for p in df["Program"].unique() if p])
    sel_program = st.selectbox("1. Program", programs, index=0)

sub_df = df if sel_program == "All" else df[df["Program"].str.contains(sel_program, case=False, na=False)]

with col2:
    specs = ["All"] + sorted([s for s in sub_df["Specialization"].unique() if s])
    sel_spec = st.selectbox("2. Specialization", specs, index=0)

if sel_spec != "All":
    sub_df = sub_df[sub_df["Specialization"] == sel_spec]

with col3:
    job_types = ["All"] + sorted([j for j in sub_df["Job Type"].unique() if j])
    sel_type = st.selectbox("3. Internship / Placement", job_types, index=0)

if sel_type != "All":
    sub_df = sub_df[sub_df["Job Type"] == sel_type]

with col4:
    places = ["All"] + sorted([pl for pl in sub_df["Place (Maharashtra)"].unique() if pl])
    sel_place = st.selectbox("4. Place (Maharashtra)", places, index=0)

if sel_place != "All":
    sub_df = sub_df[sub_df["Place (Maharashtra)"].str.contains(sel_place, case=False, na=False)]

with col5:
    modes = ["All"] + sorted([m for m in sub_df["Remote / Offline"].unique() if m])
    sel_mode = st.selectbox("5. Remote / Offline", modes, index=0)

if sel_mode != "All":
    sub_df = sub_df[sub_df["Remote / Offline"] == sel_mode]

with col6:
    batches = ["All", "2026", "2027"]
    sel_batch = st.selectbox("6. For Batch", batches, index=0)

if sel_batch != "All":
    sub_df = sub_df[sub_df["For Batch"].str.contains(sel_batch, case=False, na=False)]

# Keyword & Company Search Box
kw_col, _ = st.columns([2, 1])
with kw_col:
    keyword_query = st.text_input(
        "Keyword / Role / Company Search (e.g., AI, Cyber Security, Python, Business Analyst, Mumbai)",
        placeholder="Type any keyword...",
    )

if keyword_query.strip():
    q = keyword_query.strip()
    mask = (
        sub_df["Name"].str.contains(q, case=False, na=False)
        | sub_df["Posts / Req"].str.contains(q, case=False, na=False)
        | sub_df["Keyword"].str.contains(q, case=False, na=False)
        | sub_df["Specialization"].str.contains(q, case=False, na=False)
    )
    sub_df = sub_df[mask]

# ==========================================
# KPI METRICS & TABLE DISPLAY
# ==========================================
m1, m2, m3, m4 = st.columns(4)
m1.metric("Matching Roles / Companies", len(sub_df))
m2.metric("With Verified Email", int((sub_df["Email"].str.strip() != "").sum()))
m3.metric("With Phone Contact", int((sub_df["Contact"].str.strip() != "").sum()))
m4.metric("Unique Districts / Cities", sub_df["Place (Maharashtra)"].nunique())

display_cols = [
    "Name",
    "Contact",
    "Email",
    "Posts / Req",
    "Program",
    "Specialization",
    "Keyword",
    "Place (Maharashtra)",
    "Remote / Offline",
    "For Batch",
    "Job Type",
    "Apply URL",
]

st.dataframe(
    sub_df[display_cols],
    use_container_width=True,
    hide_index=True,
    column_config={
        "Apply URL": st.column_config.LinkColumn("Apply / LinkedIn URL", display_text="Open Link"),
        "Email": st.column_config.TextColumn("Email", width="medium"),
        "Posts / Req": st.column_config.TextColumn("Posts / Req", width="large"),
    },
)

csv_bytes = sub_df[display_cols].to_csv(index=False).encode("utf-8")
st.download_button(
    label="⬇️Download Filtered Outreach List (CSV)",
    data=csv_bytes,
    file_name="filtered_maharashtra_opportunities.csv",
    mime="text/csv",
)
