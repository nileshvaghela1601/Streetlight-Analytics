# AMC Streetlight Complaint Mining & Hotspot Analytics
# Run:
#   pip install streamlit pandas openpyxl plotly
#   streamlit run amc_complaint_analytics.py

import re
import io
import difflib
from collections import Counter
from datetime import datetime

import pandas as pd
import streamlit as st
import plotly.express as px

st.set_page_config(page_title="AMC Streetlight Complaint Analytics", layout="wide")
st.title("AMC Streetlight Complaint Mining & Hotspot Analytics")
st.caption("Upload AMC complaint data in CSV or Excel format. The dashboard cleans addresses, identifies repeat locations and mobile numbers, and calculates resolution duration where closure data exists.")

REQUIRED_FIELDS = [
    "Zone", "Ward", "Token No.", "Complaint No.", "Registration Date",
    "Registration Time", "Allocation Date", "Allocation Time", "Assigned To",
    "SLA Time", "Problem", "Location Address", "Citizen Mobile",

    "Citizen Name", "Closed_Date", "Reopened_Date", "Status"
]

ALIASES = {
    "zone": "Zone", "ward": "Ward", "token no.": "Token No.", "token no": "Token No.",
    "complaint no.": "Complaint No.", "complaint no": "Complaint No.",
    "registration date": "Registration Date", "registration time": "Registration Time",
    "allocation date": "Allocation Date", "allocation time": "Allocation Time",
    "assigned to": "Assigned To", "sla time": "SLA Time", "problem": "Problem",
    "location address": "Location Address", "citizen mobile": "Citizen Mobile",
    "citizen name": "Citizen Name", "closed_date": "Closed_Date",
    "closed date": "Closed_Date", "reopened_date": "Reopened_Date",
    "reopened date": "Reopened_Date", "status": "Status"
}

def clean_col_name(col):
    raw = str(col).strip()
    return ALIASES.get(raw.lower(), raw)

def parse_datetime(date_series, time_series=None):
    dates = date_series.fillna("").astype(str).str.strip()
    if time_series is not None:
        times = time_series.fillna("").astype(str).str.strip()
        # Correct exports such as "17:04 PM": 24-hour values must not also carry AM/PM.
        def fix_time(v):
            v = str(v).strip()
            m = re.match(r"^(\d{1,2}:\d{2}(?::\d{2})?)\s*(AM|PM)$", v, flags=re.I)
            if m:
                hour = int(m.group(1).split(":")[0])
                if hour > 12 or hour == 0:
                    return m.group(1)
            return v
        times = times.apply(fix_time)
        combined = (dates + " " + times).str.strip()
    else:
        combined = dates
    combined = combined.replace({"": None, "nan": None, "NaT": None})
    # dayfirst=True suits the supplied Indian date format (e.g. 29 Nov 2026)
    return pd.to_datetime(combined, errors="coerce", dayfirst=True)

def norm_text(value):
    if pd.isna(value):
        return ""
    s = str(value).lower().strip()
    s = s.replace("&", " and ")
    s = re.sub(r"[^a-z0-9]+", " ", s)
    s = re.sub(r"\b(gujarat|india|ahmedabad)\b", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def norm_mobile(value):
    if pd.isna(value):
        return ""
    digits = re.sub(r"\D", "", str(value))
    # Keep last 10 digits where country code / prefixes are present.
    return digits[-10:] if len(digits) >= 10 else digits

def split_address(value):
    if pd.isna(value):
        return []
    # Split on commas, semicolons, line breaks, and repeated whitespace.
    parts = re.split(r"[,;\n\r]+", str(value))
    return [re.sub(r"\s+", " ", p).strip(" .-") for p in parts if p.strip(" .-")]

def load_data(uploaded):
    if uploaded.name.lower().endswith(".csv"):
        try:
            df = pd.read_csv(uploaded, dtype=str, encoding="utf-8-sig")
        except UnicodeDecodeError:
            uploaded.seek(0)
            df = pd.read_csv(uploaded, dtype=str, encoding="latin-1")
    else:
        df = pd.read_excel(uploaded, dtype=str)
    df.columns = [clean_col_name(c) for c in df.columns]
    return df

def prepare(df):
    df = df.copy()
    for c in REQUIRED_FIELDS:
        if c not in df.columns:
            df[c] = ""
    for c in df.columns:
        df[c] = df[c].fillna("").astype(str).str.strip()

    df["Registration_DT"] = parse_datetime(df["Registration Date"], df["Registration Time"])
    df["Allocation_DT"] = parse_datetime(df["Allocation Date"], df["Allocation Time"])
    df["Closed_DT"] = parse_datetime(df["Closed_Date"])
    df["Reopened_DT"] = parse_datetime(df["Reopened_Date"])

    # If closure date contains a time, pandas will parse it; if only date is present,
    # duration is date-granular unless a separate closure-time column is supplied.
    if "Closed_Time" in df.columns:
        closed_with_time = parse_datetime(df["Closed_Date"], df["Closed_Time"])
        df["Closed_DT"] = closed_with_time.fillna(df["Closed_DT"])

    df["Resolution_Hours"] = (df["Closed_DT"] - df["Registration_DT"]).dt.total_seconds() / 3600
    df.loc[df["Resolution_Hours"] < 0, "Resolution_Hours"] = pd.NA
    df["Allocation_Delay_Hours"] = (df["Allocation_DT"] - df["Registration_DT"]).dt.total_seconds() / 3600
    df.loc[df["Allocation_Delay_Hours"] < 0, "Allocation_Delay_Hours"] = pd.NA
    df["SLA_Hours"] = pd.to_numeric(df["SLA Time"].str.extract(r"(\d+(?:\.\d+)?)")[0], errors="coerce")

    df["Status_Clean"] = df["Status"].str.strip().str.lower().replace("", "unknown")
    df["Zone_Clean"] = df["Zone"].replace("", "Not specified")
    df["Ward_Clean"] = df["Ward"].replace("", "Not specified")
    df["Employee_Clean"] = df["Assigned To"].replace("", "Not assigned")
    df["Mobile_Clean"] = df["Citizen Mobile"].apply(norm_mobile)
    df["Address_Clean"] = df["Location Address"].apply(norm_text)
    df["Address_Parts"] = df["Location Address"].apply(split_address)
    df["Address_Hotspot"] = df.apply(
        lambda r: (r["Ward_Clean"] + " | " + (r["Address_Clean"] or "Address not provided")), axis=1
    )
    df["SLA_Result"] = "Not assessable"
    has_close = df["Closed_DT"].notna() & df["Registration_DT"].notna() & df["SLA_Hours"].notna()
    df.loc[has_close & (df["Resolution_Hours"] <= df["SLA_Hours"]), "SLA_Result"] = "Closed within SLA"
    df.loc[has_close & (df["Resolution_Hours"] > df["SLA_Hours"]), "SLA_Result"] = "Closed after SLA"
    pending = df["Closed_DT"].isna() & df["Registration_DT"].notna() & df["SLA_Hours"].notna()
    df.loc[pending & ((pd.Timestamp.now() - df["Registration_DT"]).dt.total_seconds() / 3600 <= df["SLA_Hours"]), "SLA_Result"] = "Pending within SLA"
    df.loc[pending & ((pd.Timestamp.now() - df["Registration_DT"]).dt.total_seconds() / 3600 > df["SLA_Hours"]), "SLA_Result"] = "Pending SLA breached"
    return df

def grouped_count(df, keys, name="Complaints"):
    return df.groupby(keys, dropna=False).size().reset_index(name=name).sort_values(name, ascending=False)

def fuzzy_address_groups(df, threshold=0.88, max_rows=1500):
    """Conservative near-duplicate grouping within each ward; large datasets use exact normalization."""
    subset = df[df["Address_Clean"] != ""].copy()
    subset["Ward_Clean"] = subset["Ward_Clean"].fillna("Not specified")
    unique = subset[["Ward_Clean", "Address_Clean"]].drop_duplicates()
    if len(unique) > max_rows:
        return None
    mapping = {}
    for ward, group in unique.groupby("Ward_Clean"):
        addresses = group["Address_Clean"].tolist()
        representatives = []
        for addr in addresses:
            match = None
            for rep in representatives:
                if difflib.SequenceMatcher(None, addr, rep).ratio() >= threshold:
                    match = rep
                    break
            if match is None:
                representatives.append(addr)
                match = addr
            mapping[(ward, addr)] = match
    subset["Similar_Address_Group"] = subset.apply(
        lambda r: mapping.get((r["Ward_Clean"], r["Address_Clean"]), r["Address_Clean"]), axis=1
    )
    return subset

st.sidebar.header("Data input")
uploaded = st.sidebar.file_uploader("Upload complaint file", type=["csv", "xlsx", "xls"])
st.sidebar.caption("Expected columns include Zone, Ward, Registration Date/Time, Assigned To, SLA Time, Problem, Location Address, Citizen Mobile, Closed_Date, Reopened_Date and Status.")
st.sidebar.markdown("---")
fuzzy_on = st.sidebar.checkbox("Group similar address spellings (slower)", value=True)
threshold = st.sidebar.slider("Address similarity threshold", 0.70, 0.99, 0.88, 0.01)

if not uploaded:
    st.info("Upload your AMC complaint CSV or Excel file to start the analysis.")
    st.markdown("""
    **Recommended input:** Export the complaint register to Excel/CSV. Keep one complaint per row.

    **For accurate resolution duration:** include `Closed_Date` and, if available, `Closed_Time`. A date-only closure field gives date-level rather than exact-hour precision.

    **For repeat-complaint analysis:** retain citizen mobile numbers and full location addresses.
    """)
    st.stop()

try:
    raw = load_data(uploaded)
    data = prepare(raw)
except Exception as e:
    st.error(f"Could not read or process the file: {e}")
    st.stop()

# Filters
st.sidebar.header("Filters")
zones = sorted(data["Zone_Clean"].unique().tolist())
wards = sorted(data["Ward_Clean"].unique().tolist())
statuses = sorted(data["Status_Clean"].unique().tolist())
sel_zones = st.sidebar.multiselect("Zone", zones, default=zones)
sel_wards = st.sidebar.multiselect("Ward", wards, default=wards)
sel_status = st.sidebar.multiselect("Status", statuses, default=statuses)
filtered = data[
    data["Zone_Clean"].isin(sel_zones) &
    data["Ward_Clean"].isin(sel_wards) &
    data["Status_Clean"].isin(sel_status)
].copy()

# KPI row
total = len(filtered)
closed = filtered["Closed_DT"].notna().sum()
open_count = total - closed
reopened = filtered["Reopened_DT"].notna().sum()
valid_duration = filtered["Resolution_Hours"].dropna()
avg_duration = valid_duration.mean() if len(valid_duration) else None
sla_breach = filtered["SLA_Result"].isin(["Pending SLA breached", "Closed after SLA"]).sum()

k = st.columns(6)
k[0].metric("Total complaints", f"{total:,}")
k[1].metric("Open / not closed", f"{open_count:,}")
k[2].metric("Closed", f"{closed:,}")
k[3].metric("Reopened", f"{reopened:,}")
k[4].metric("Avg. resolution (hrs)", f"{avg_duration:.1f}" if pd.notna(avg_duration) else "N/A")
k[5].metric("SLA breached", f"{sla_breach:,}")

tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "Executive Summary", "Resolution & SLA", "Ward Hotspots",
    "Address Mining", "Mobile & Repeat Citizens", "Employee & Raw Data"
])

with tab1:
    st.subheader("Complaint distribution")
    c1, c2 = st.columns(2)
    with c1:
        zone_counts = grouped_count(filtered, ["Zone_Clean"])
        if not zone_counts.empty:
            st.plotly_chart(px.bar(zone_counts, x="Zone_Clean", y="Complaints", title="Complaints by Zone"), use_container_width=True)
    with c2:
        ward_counts = grouped_count(filtered, ["Ward_Clean"]).head(20)
        if not ward_counts.empty:
            st.plotly_chart(px.bar(ward_counts, x="Ward_Clean", y="Complaints", title="Top 20 Wards"), use_container_width=True)
    c3, c4 = st.columns(2)
    with c3:
        status_counts = grouped_count(filtered, ["Status_Clean"])
        st.plotly_chart(px.pie(status_counts, names="Status_Clean", values="Complaints", title="Status split"), use_container_width=True)
    with c4:
        problem_counts = grouped_count(filtered, ["Problem"]).head(15)
        st.plotly_chart(px.bar(problem_counts, x="Complaints", y="Problem", orientation="h", title="Top problem descriptions"), use_container_width=True)
    st.subheader("Ward-wise summary")
    ward_summary = filtered.groupby(["Zone_Clean", "Ward_Clean"], dropna=False).agg(
        Complaints=("Complaint No.", "count"),
        Closed=("Closed_DT", "count"),
        Unique_Mobiles=("Mobile_Clean", lambda x: x[x != ""].nunique()),
        Unique_Locations=("Address_Clean", lambda x: x[x != ""].nunique()),
        Avg_Resolution_Hours=("Resolution_Hours", "mean")
    ).reset_index().sort_values("Complaints", ascending=False)
    st.dataframe(ward_summary, use_container_width=True, hide_index=True)

with tab2:
    st.subheader("Complaint resolution duration")
    duration_data = filtered[filtered["Resolution_Hours"].notna()].copy()
    if duration_data.empty:
        st.warning("No valid closed complaints with registration and closure timestamps are available. Resolution duration will appear when Closed_Date (and ideally Closed_Time) is populated.")
    else:
        d1, d2, d3 = st.columns(3)
        d1.metric("Complaints with calculable duration", len(duration_data))
        d2.metric("Average hours", f'{duration_data["Resolution_Hours"].mean():.2f}')
        d3.metric("Median hours", f'{duration_data["Resolution_Hours"].median():.2f}')
        st.plotly_chart(px.histogram(duration_data, x="Resolution_Hours", nbins=20, title="Resolution time distribution (hours)"), use_container_width=True)
        st.dataframe(duration_data[["Complaint No.", "Ward", "Registration_DT", "Closed_DT", "Resolution_Hours", "Assigned To"]].sort_values("Resolution_Hours", ascending=False), use_container_width=True, hide_index=True)
    st.subheader("SLA position")
    sla_counts = grouped_count(filtered, ["SLA_Result"])
    st.dataframe(sla_counts, use_container_width=True, hide_index=True)
    st.caption("Pending SLA is calculated against the computer's current date/time. Closed SLA is calculated from registration to closure. Confirm that the source timestamps and timezone are correct.")

with tab3:
    st.subheader("Location hotspots by ward")
    hotspot = grouped_count(filtered[filtered["Address_Clean"] != ""], ["Zone_Clean", "Ward_Clean", "Address_Hotspot"])
    if not hotspot.empty:
        st.dataframe(hotspot.head(100), use_container_width=True, hide_index=True)
        st.plotly_chart(px.bar(hotspot.head(25), x="Complaints", y="Address_Hotspot", color="Ward_Clean", orientation="h", title="Top 25 repeated address hotspots"), use_container_width=True)
    else:
        st.info("No usable address values in the selected data.")
    st.markdown("**How hotspots are defined:** same normalized address within the same ward. City/state/country words, punctuation and repeated spaces are removed; ward is retained so identical street names in different wards are not merged.")
    if fuzzy_on:
        fuzzy = fuzzy_address_groups(filtered, threshold=threshold)
        if fuzzy is None:
            st.warning("There are more than 1,500 unique ward/address combinations. Similar-spelling grouping was skipped for performance; exact normalized hotspots are still available.")
        elif not fuzzy.empty:
            fuzzy_hot = grouped_count(fuzzy, ["Zone_Clean", "Ward_Clean", "Similar_Address_Group"], "Complaints")
            fuzzy_hot = fuzzy_hot[fuzzy_hot["Complaints"] > 1]
            st.subheader("Possible similar-address groups (review before treating as same location)")
            st.dataframe(fuzzy_hot.head(100), use_container_width=True, hide_index=True)

with tab4:
    st.subheader("Address component mining")
    parts = []
    for _, row in filtered.iterrows():
        for part in row["Address_Parts"]:
            cleaned = norm_text(part)
            if len(cleaned) >= 3:
                parts.append({"Zone": row["Zone_Clean"], "Ward": row["Ward_Clean"], "Address Component": part, "Component_Normalized": cleaned})
    if parts:
        part_df = pd.DataFrame(parts)
        component_counts = part_df.groupby(["Ward", "Component_Normalized"]).size().reset_index(name="Mentions").sort_values("Mentions", ascending=False)
        display_components = component_counts.merge(
            part_df[["Ward", "Component_Normalized", "Address Component"]].drop_duplicates(),
            on=["Ward", "Component_Normalized"], how="left"
        )
        st.write("Address components are split using commas, semicolons and line breaks. Frequent components may indicate society names, roads, chowks, gates, temples, schools or other landmarks.")
        st.dataframe(display_components[["Ward", "Address Component", "Mentions"]].head(150), use_container_width=True, hide_index=True)
    else:
        st.info("No address components found.")
    st.subheader("Full address list, standardized")
    address_view = filtered[["Zone", "Ward", "Complaint No.", "Location Address", "Address_Clean"]].copy()
    st.dataframe(address_view, use_container_width=True, hide_index=True)

with tab5:
    st.subheader("Mobile number frequency")
    mobiles = filtered[filtered["Mobile_Clean"] != ""].copy()
    if mobiles.empty:
        st.info("No valid mobile numbers found.")
    else:
        mobile_counts = grouped_count(mobiles, ["Mobile_Clean"], "Complaint_Count")
        mobile_counts = mobile_counts.merge(
            mobiles.groupby("Mobile_Clean")["Citizen Name"].agg(lambda x: ", ".join(sorted(set(v for v in x if v)))).reset_index(name="Citizen_Names"),
            on="Mobile_Clean", how="left"
        )
        mobile_counts = mobile_counts.merge(
            mobiles.groupby("Mobile_Clean")["Ward"].agg(lambda x: ", ".join(sorted(set(v for v in x if v)))).reset_index(name="Wards"),
            on="Mobile_Clean", how="left"
        )
        mobile_counts["Repeat_Flag"] = mobile_counts["Complaint_Count"] > 1
        st.metric("Unique mobile numbers", mobile_counts["Mobile_Clean"].nunique())
        st.metric("Mobile numbers with multiple complaints", int(mobile_counts["Repeat_Flag"].sum()))
        st.dataframe(mobile_counts.sort_values("Complaint_Count", ascending=False), use_container_width=True, hide_index=True)
        st.caption("Mobile numbers are normalized to their last 10 digits. Check shared family/office numbers before concluding that complaints are from the same person.")
    st.subheader("Repeat complaint records")
    repeat_numbers = set(mobile_counts.loc[mobile_counts["Repeat_Flag"], "Mobile_Clean"]) if not mobiles.empty else set()
    repeat_rows = mobiles[mobiles["Mobile_Clean"].isin(repeat_numbers)] if repeat_numbers else mobiles.iloc[0:0]
    st.dataframe(repeat_rows[["Mobile_Clean", "Citizen Name", "Ward", "Complaint No.", "Registration Date", "Location Address", "Status"]], use_container_width=True, hide_index=True)

with tab6:
    st.subheader("Employee allocation analysis")
    emp = grouped_count(filtered, ["Employee_Clean"], "Allocated_Complaints")
    st.dataframe(emp, use_container_width=True, hide_index=True)
    if not emp.empty:
        st.plotly_chart(px.bar(emp.head(25), x="Employee_Clean", y="Allocated_Complaints", title="Complaints assigned by employee"), use_container_width=True)
    st.subheader("Complaint-level cleaned data")
    show_cols = [c for c in REQUIRED_FIELDS if c in filtered.columns]
    extra_cols = ["Registration_DT", "Allocation_DT", "Closed_DT", "Resolution_Hours", "Allocation_Delay_Hours", "SLA_Result", "Mobile_Clean", "Address_Clean"]
    st.dataframe(filtered[show_cols + extra_cols], use_container_width=True, hide_index=True)

# Export workbook with analysis sheets
def make_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Cleaned_Complaints", index=False)
        grouped_count(df, ["Zone_Clean"]).to_excel(writer, sheet_name="Zone_Summary", index=False)
        grouped_count(df, ["Ward_Clean"]).to_excel(writer, sheet_name="Ward_Summary", index=False)
        grouped_count(df, ["Zone_Clean", "Ward_Clean", "Address_Hotspot"]).to_excel(writer, sheet_name="Address_Hotspots", index=False)
        grouped_count(df[df["Mobile_Clean"] != ""], ["Mobile_Clean"]).to_excel(writer, sheet_name="Mobile_Frequency", index=False)
        grouped_count(df, ["Employee_Clean"]).to_excel(writer, sheet_name="Employee_Summary", index=False)
        grouped_count(df, ["SLA_Result"]).to_excel(writer, sheet_name="SLA_Summary", index=False)
        resolved = df[df["Resolution_Hours"].notna()]
        resolved[["Complaint No.", "Ward", "Registration_DT", "Closed_DT", "Resolution_Hours", "Assigned To"]].to_excel(writer, sheet_name="Resolution_Duration", index=False)
    output.seek(0)
    return output

st.sidebar.markdown("---")
st.sidebar.download_button(
    "Download filtered analysis (Excel)",
    data=make_excel(filtered),
    file_name="AMC_Streetlight_Complaint_Analysis.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True
)
st.sidebar.download_button(
    "Download cleaned data (CSV)",
    data=filtered.to_csv(index=False).encode("utf-8-sig"),
    file_name="AMC_Streetlight_Cleaned_Complaints.csv",
    mime="text/csv",
    use_container_width=True
)

st.markdown("---")
st.caption("Data-quality note: this tool does not geocode addresses or prove that two differently written addresses are the same physical point. Similar-address groups are candidate matches and should be verified by field staff. Protect citizen mobile numbers and share reports only with authorized personnel.")
