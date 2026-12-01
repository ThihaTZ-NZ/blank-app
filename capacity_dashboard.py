"""Independent historical capacity and consolidation opportunity dashboard — v8.1.

Add to an existing Streamlit app with:
    from capacity_dashboard import run_capacity_dashboard
    ...
    if dashboard_mode == 'Capacity & freight economics':
        run_capacity_dashboard()
        st.stop()

No shipment-level joins to the separate Shipping Info / SKU Data export.
"""

from __future__ import annotations

from io import BytesIO
import math
from itertools import combinations
from collections import Counter
import re
from numbers import Number

import pandas as pd
import streamlit as st

RAW_SHEET = "Raw consol Shipments"
REQUIRED = [
    "Departure Date", "Arrival Date", "Container Mode", "Port of Origin",
    "Port of Destination", "Total 20s", "Total 40s", "Total m³",
    "Total ActWt KG",
]
CAP_20 = 33.0  # illustrative nominal internal m3 of a standard 20GP
CAP_40_GP = 67.0  # illustrative nominal internal m3 of a standard 40GP
CAP_40_HC = 76.0  # illustrative nominal internal m3 of a standard 40HC


def _port_name(value):
    if pd.isna(value):
        return ""
    s = str(value).strip().upper()
    # Example: 'CNSUD — SHUNDE PT' -> 'SHUNDE PT'. Keep 'PT' for display.
    s = re.split(r"\s+[—–-]\s+", s, maxsplit=1)[-1]
    return re.sub(r"\s+", " ", s).strip()


def _as_number(s):
    return pd.to_numeric(s.astype(str).str.replace(",", "", regex=False), errors="coerce")


def _as_dates(s):
    """Accept Excel-formatted dates and occasionally unformatted Excel serials."""
    serial_mask = s.map(lambda x: isinstance(x, Number) and pd.notna(x) and 20000 <= x <= 90000)
    result = pd.to_datetime(s.mask(serial_mask), errors="coerce")
    if serial_mask.any():
        result.loc[serial_mask] = pd.to_datetime(
            pd.to_numeric(s.loc[serial_mask], errors="coerce"),
            unit="D", origin="1899-12-30", errors="coerce"
        )
    return result


def load_capacity_workbook(file_bytes):
    """Read the supplementary Excel workbook without changing any source rows."""
    book = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")
    if RAW_SHEET not in book.sheet_names:
        raise ValueError(f"Worksheet '{RAW_SHEET}' is required. Found: {book.sheet_names}")

    raw = pd.read_excel(book, sheet_name=RAW_SHEET)
    raw.columns = [str(c).strip() for c in raw.columns]
    missing = [c for c in REQUIRED if c not in raw.columns]
    if missing:
        raise ValueError("Missing required column(s): " + ", ".join(missing))

    # Keep the source-row identity, including duplicates, for auditing.
    df = raw.copy()
    df.insert(0, "Source Row", range(2, len(df) + 2))
    for c in ["Departure Date", "Arrival Date"]:
        df[c] = _as_dates(df[c])
    for c in ["Total 20s", "Total 40s", "Total TEU", "Total m³", "Total ActWt KG", "Transit Days"]:
        if c in df:
            df[c] = _as_number(df[c])
        else:
            df[c] = pd.NA

    df["Origin"] = df["Port of Origin"].map(_port_name)
    df["Destination"] = df["Port of Destination"].map(_port_name)
    for c in ["Carrier Name", "Supplier Number", "HAZMAT", "Year Qtr", "Container Mode", "Job Type"]:
        if c not in df:
            df[c] = ""
        df[c] = df[c].fillna("").astype(str).str.strip()
    df["Container Mode"] = df["Container Mode"].str.upper()
    df["HAZMAT"] = df["HAZMAT"].str.upper()
    df["Containers"] = df["Total 20s"] + df["Total 40s"]
    df["Derived TEU"] = df["Total 20s"] + 2 * df["Total 40s"]
    df["Calculated Transit Days"] = (df["Arrival Date"] - df["Departure Date"]).dt.days

    # Separate source-data distinction: 20-foot units are identifiable, but
    # the supplementary workbook groups standard and high-cube 40-foot units.
    # Use 40HC as the preferred baseline (based on prevalence in the *other*
    # historical export), not as a verified equipment attribution here.
    df["Capacity HC baseline m³"] = (
        df["Total 20s"] * CAP_20 + df["Total 40s"] * CAP_40_HC
    )
    df["Capacity GP sensitivity m³"] = (
        df["Total 20s"] * CAP_20 + df["Total 40s"] * CAP_40_GP
    )
    valid_capacity = (
        df["Container Mode"].eq("FCL")
        & df["Containers"].gt(0)
        & df["Total 20s"].ge(0)
        & df["Total 40s"].ge(0)
        & df["Total m³"].notna()
        & df["Total m³"].gt(0)
        & df["Capacity GP sensitivity m³"].gt(0)
    )
    df["Ratio HC baseline"] = float("nan")
    df["Ratio GP sensitivity"] = float("nan")
    df.loc[valid_capacity, "Ratio HC baseline"] = (
        df.loc[valid_capacity, "Total m³"]
        / df.loc[valid_capacity, "Capacity HC baseline m³"]
    )
    df.loc[valid_capacity, "Ratio GP sensitivity"] = (
        df.loc[valid_capacity, "Total m³"]
        / df.loc[valid_capacity, "Capacity GP sensitivity m³"]
    )
    df["Capacity Eligible"] = valid_capacity

    # Equipment configuration is classified at the *freight-job* level.
    df["Equipment Configuration"] = "Missing/invalid equipment"
    fcl = df["Container Mode"].eq("FCL")
    good_counts = df["Total 20s"].ge(0) & df["Total 40s"].ge(0)
    df.loc[~fcl, "Equipment Configuration"] = "Non-FCL"
    df.loc[fcl & good_counts & df["Total 20s"].gt(0)
           & df["Total 40s"].eq(0), "Equipment Configuration"] = "20GP only"
    df.loc[fcl & good_counts & df["Total 20s"].eq(0)
           & df["Total 40s"].gt(0), "Equipment Configuration"] = "40-foot only"
    df.loc[fcl & good_counts & df["Total 20s"].gt(0)
           & df["Total 40s"].gt(0), "Equipment Configuration"] = "Mixed 20GP + 40-foot"

    df["Month"] = df["Departure Date"].dt.to_period("M").dt.to_timestamp()

    summaries = {}
    for sheet in ["Agregate Data", "TEU by FIN MONTH"]:
        if sheet in book.sheet_names:
            summaries[sheet] = pd.read_excel(book, sheet_name=sheet, header=None)
    return df, summaries


def data_quality(df):
    checks = [
        ("Source freight-job rows", len(df)),
        ("Missing departure dates", int(df["Departure Date"].isna().sum())),
        ("Missing arrival dates", int(df["Arrival Date"].isna().sum())),
        ("Missing origin/destination", int((df["Origin"].eq("") | df["Destination"].eq("")).sum())),
        ("Missing/non-numeric cargo volume", int(df["Total m³"].isna().sum())),
        ("FCL with zero cargo volume and positive container count", int((df["Container Mode"].eq("FCL") & df["Containers"].gt(0) & df["Total m³"].eq(0)).sum())),
        ("FCL with zero reported cargo weight", int((df["Container Mode"].eq("FCL") & df["Containers"].gt(0) & df["Total ActWt KG"].eq(0)).sum())),
        ("Missing/non-numeric cargo weight", int(df["Total ActWt KG"].isna().sum())),
        ("Missing equipment quantities", int(df[["Total 20s", "Total 40s"]].isna().any(axis=1).sum())),
        ("Negative volume/weight/equipment", int((df[["Total 20s", "Total 40s", "Total m³", "Total ActWt KG"]].lt(0).any(axis=1)).sum())),
        ("FCL with zero containers", int((df["Container Mode"].eq("FCL") & df["Containers"].eq(0)).sum())),
        ("TEU mismatch (reported vs derived)", int((df["Total TEU"].notna() & df["Derived TEU"].notna() & df["Total TEU"].ne(df["Derived TEU"])).sum())),
        ("Negative actual-date transit", int(df["Calculated Transit Days"].lt(0).sum())),
        ("Recorded vs actual-date transit mismatch", int((df["Transit Days"].notna() & df["Calculated Transit Days"].notna() & df["Transit Days"].ne(df["Calculated Transit Days"])).sum())),
        ("FCL cargo above maximum nominal capacity", int(df["Ratio HC baseline"].gt(1).sum())),
        ("FCL rows with airport-labelled origin", int((df["Container Mode"].eq("FCL") & df["Origin"].str.contains(r"\b(?:APT|AIRPORT)\b", case=False, na=False)).sum())),
    ]
    return pd.DataFrame(checks, columns=["Check", "Count"])


def lane_summary(df):
    if df.empty:
        return pd.DataFrame()
    d = df.copy()
    transit_ok = d["Calculated Transit Days"].between(0, 120)
    d["Valid Transit"] = d["Calculated Transit Days"].where(transit_ok)
    out = d.groupby(["Origin", "Destination"], dropna=False).agg(
        **{
            "Jobs": ("Source Row", "count"),
            "Cargo m³": ("Total m³", "sum"),
            "Median m³/job": ("Total m³", "median"),
            "P75 m³/job": ("Total m³", lambda x: x.quantile(.75)),
            "20-foot containers": ("Total 20s", "sum"),
            "40-foot containers": ("Total 40s", "sum"),
            "Median actual transit days": ("Valid Transit", "median"),
        }
    ).reset_index()
    return out.sort_values(["Jobs", "Cargo m³"], ascending=False).reset_index(drop=True)



def describe_equipment(n20, n40, subtype="40-foot (unclassified)"):
    """Equipment labels reflect what is observed versus only assumed."""
    labels = []
    if n20:
        labels.append(f"{n20} × 20GP")
    if n40:
        labels.append(f"{n40} × {subtype}")
    return " + ".join(labels) if labels else "No recorded containers"


def propose_configuration(volume_m3, weight_kg, existing_count, *,
                          forty_type="40HC", usable_fraction=1.0,
                          payload_20kg=28000, payload_40kg=26000):
    """Find the least-number-of-containers combination based on *aggregate* bounds.

    This is NOT a bin-packing/loading solver. It checks only whether group totals
    are below total assumed usable volume and total assumed payload. Individual
    cartons may not fit, payload may not be distributable and readiness is unknown.
    Searches at most the historically recorded count; if none passes, reports
    capacity-assumption/data review instead of inventing an extra-container plan.
    """
    if forty_type not in ("40HC", "40GP"):
        raise ValueError("40-foot type must be 40HC or 40GP")
    if existing_count < 1 or volume_m3 <= 0 or weight_kg <= 0:
        return None
    cap40 = CAP_40_HC if forty_type == "40HC" else CAP_40_GP
    for count in range(1, int(existing_count) + 1):
        feasible = []
        for n40 in range(count + 1):
            n20 = count - n40
            usable_volume = usable_fraction * (n20 * CAP_20 + n40 * cap40)
            payload = n20 * payload_20kg + n40 * payload_40kg
            if volume_m3 <= usable_volume + 1e-9 and weight_kg <= payload + 1e-9:
                # At the same container count favour less unused nominal volume;
                # this is a packing heuristic, NOT a cost-minimisation objective.
                spare = usable_volume - volume_m3
                feasible.append((spare, -n40, n20, n40, usable_volume, payload))
        if feasible:
            _, _, n20, n40, usable_volume, payload = min(feasible)
            return {
                "n20": n20, "n40": n40, "count": count,
                "label": describe_equipment(n20, n40, subtype=f"{forty_type} (assumed)"),
                "usable_m3": usable_volume, "payload_kg": payload,
                "spare_m3": usable_volume - volume_m3,
                "spare_kg": payload - weight_kg,
            }
    return None


def _eligible_screening_rows(df):
    """Exclude unverified records, retaining all original rows in the quality tab."""
    valid = (
        df["Container Mode"].eq("FCL")
        & df["Departure Date"].notna()
        & df["Origin"].ne("") & df["Destination"].ne("")
        & df["Total 20s"].ge(0) & df["Total 40s"].ge(0)
        & df["Containers"].gt(0)
        & df["Total m³"].gt(0)
        & df["Total ActWt KG"].gt(0)
        & df["HAZMAT"].eq("NO")
        & ~df["Origin"].str.contains(r"\b(?:APT|AIRPORT)\b", case=False, na=False)
        & df["Capacity Eligible"]
        & df["Ratio HC baseline"].le(1.0)
    )
    d = df.loc[valid].copy()
    signature = [
        "Departure Date", "Arrival Date", "Origin", "Destination",
        "Supplier Number", "Carrier Name", "Total 20s", "Total 40s",
        "Total m³", "Total ActWt KG", "Container Mode",
    ]
    d["Possible duplicate source row"] = d.duplicated(
        subset=signature, keep=False
    )
    return d


def screen_configuration_groups(df, *, window_days=14, group_size=2,
                                forty_type="40HC", usable_fraction=1.0,
                                payload_20kg=28000, payload_40kg=26000,
                                max_groups=30000, per_lane_cap=None):
    """All-route route/date screening followed by aggregate volume/payload testing.

    Ports are FIXED: both origin and destination must be identical across
    every member. No cross-island destination rerouting or inventory allocation.
    Multiple candidate groups may share source rows; the results are alternatives.

    Groups of size >2 can be combinatorial. A disclosed per-corridor bound keeps
    the UI responsive; whenever a bound is met the search is INCOMPLETE.
    """
    if group_size not in (2, 3, 4):
        raise ValueError("Group size must be 2, 3 or 4")
    if not (0 < usable_fraction <= 1):
        raise ValueError("Usable-volume fraction must be >0 and <=1")
    eligible = _eligible_screening_rows(df)
    lane_groups = list(eligible.groupby(["Origin", "Destination"], sort=True))
    if per_lane_cap is None:
        per_lane_cap = 20000 if group_size == 2 else 800
    results = []
    truncated = False
    incomplete_lanes = 0
    candidate_number = 0
    for (origin, destination), lane in lane_groups:
        records = lane.sort_values(["Departure Date", "Source Row"]).to_dict("records")
        lane_generated = 0
        lane_cutoff = False
        # Anchor the earliest job, then choose remaining jobs within the entire
        # departure-span window. No port mixing can occur by construction.
        for i, first in enumerate(records):
            compatible = []
            for j in range(i + 1, len(records)):
                gap = (records[j]["Departure Date"] - first["Departure Date"]).days
                if gap > window_days:
                    break
                compatible.append(j)
            if len(compatible) < group_size - 1:
                continue
            for others in combinations(compatible, group_size - 1):
                members = [first] + [records[j] for j in others]
                total_volume = sum(float(x["Total m³"]) for x in members)
                total_weight = sum(float(x["Total ActWt KG"]) for x in members)
                existing_20 = sum(int(x["Total 20s"]) for x in members)
                existing_40 = sum(int(x["Total 40s"]) for x in members)
                existing_count = existing_20 + existing_40
                solution = propose_configuration(
                    total_volume, total_weight, existing_count,
                    forty_type=forty_type, usable_fraction=usable_fraction,
                    payload_20kg=payload_20kg, payload_40kg=payload_40kg,
                )
                reduction = existing_count - solution["count"] if solution else None
                # Separate-job alternative is essential: a reported-to-proposed
                # reduction may be achievable by re-equipping the original jobs,
                # without pooling two or more shipments at all.
                individual_plans = [
                    propose_configuration(
                        float(job["Total m³"]), float(job["Total ActWt KG"]),
                        int(job["Containers"]), forty_type=forty_type,
                        usable_fraction=usable_fraction,
                        payload_20kg=payload_20kg, payload_40kg=payload_40kg,
                    )
                    for job in members
                ]
                separate_best = (
                    sum(plan["count"] for plan in individual_plans)
                    if all(plan is not None for plan in individual_plans)
                    else None
                )
                incremental_pooling = (
                    max(0, separate_best - solution["count"])
                    if separate_best is not None and solution is not None else None
                )
                equipment_only = (
                    max(0, existing_count - separate_best)
                    if separate_best is not None else None
                )
                suppliers = [x["Supplier Number"] for x in members]
                supplier_set = set(s for s in suppliers if s)
                if len(supplier_set) > 1:
                    relationship = "Different suppliers"
                elif any(not s for s in suppliers):
                    relationship = "Unknown supplier"
                else:
                    relationship = "Same supplier"
                if solution is None or separate_best is None:
                    status = "Configuration or source-data review required"
                elif incremental_pooling > 0:
                    status = "Incremental pooling benefit — review"
                elif equipment_only > 0:
                    status = "Equipment reconfiguration only — no pooling benefit"
                else:
                    status = "No theoretical count reduction"
                # Residual-capacity absorption: aggregate cargo could fit within
                # ONE member job's existing nominal equipment allocation.
                absorbs_into = []
                if solution and incremental_pooling is not None and incremental_pooling > 0:
                    cap40 = CAP_40_HC if forty_type == "40HC" else CAP_40_GP
                    for job in members:
                        n20 = int(job["Total 20s"])
                        n40 = int(job["Total 40s"])
                        cap = usable_fraction * (n20 * CAP_20 + n40 * cap40)
                        payload = n20 * payload_20kg + n40 * payload_40kg
                        if total_volume <= cap + 1e-9 and total_weight <= payload + 1e-9:
                            absorbs_into.append(int(job["Source Row"]))
                mechanism = (
                    "Residual-capacity absorption (aggregate test)"
                    if absorbs_into else
                    "Pool cargo into fewer containers (aggregate test)"
                    if incremental_pooling is not None and incremental_pooling > 0 else
                    "Separate-job equipment reconfiguration only"
                    if equipment_only is not None and equipment_only > 0 else
                    "No pooling count benefit identified"
                )
                refs = [int(x["Source Row"]) for x in members]
                dates = [x["Departure Date"] for x in members]
                candidate_number += 1
                results.append({
                    "Candidate ID": f"G{candidate_number:06d}",
                    "Origin": origin, "Destination": destination,
                    "Group size": group_size,
                    "Source rows": ", ".join(map(str, refs)),
                    "Source Row A": refs[0],
                    "Source Row B": refs[1],
                    "Earliest departure": min(dates),
                    "Latest departure": max(dates),
                    "Departure span (days)": (max(dates) - min(dates)).days,
                    "Supplier relationship": relationship,
                    "Supplier IDs": ", ".join(sorted(supplier_set)) or "Unknown",
                    "Combined cargo m³": round(total_volume, 3),
                    "Combined cargo kg": round(total_weight, 2),
                    "Existing 20GP": existing_20,
                    "Existing 40-foot": existing_40,
                    "Existing containers": existing_count,
                    "Existing configuration": describe_equipment(existing_20, existing_40),
                    "Proposed configuration": solution["label"] if solution else "Not supported at existing count",
                    "Separately optimised container count": separate_best,
                    "Theoretical containers needed": solution["count"] if solution else None,
                    "Theoretical reduction": reduction,
                    "Equipment-only count improvement": equipment_only,
                    "Incremental pooling gain": incremental_pooling,
                    "Estimated spare usable volume m³": round(solution["spare_m3"], 2) if solution else None,
                    "Estimated spare aggregate payload kg": round(solution["spare_kg"], 1) if solution else None,
                    "Review category": status,
                    "Possible mechanism": mechanism,
                    "Potential absorbing source rows": ", ".join(map(str, absorbs_into)),
                    "Possible duplicate input": any(x["Possible duplicate source row"] for x in members),
                })
                lane_generated += 1
                if lane_generated >= per_lane_cap or len(results) >= max_groups:
                    lane_cutoff = True
                    break
            if lane_cutoff:
                break
        if lane_cutoff:
            truncated = True
            incomplete_lanes += 1
        if len(results) >= max_groups:
            truncated = True
            break
    if not results:
        return pd.DataFrame(), truncated, len(eligible), incomplete_lanes

    candidates = pd.DataFrame(results)
    counts = Counter(
        int(ref.strip())
        for names in candidates["Source rows"]
        for ref in names.split(",")
    )
    candidates["Overlaps other candidates"] = candidates["Source rows"].map(
        lambda t: any(counts[int(ref.strip())] > 1 for ref in t.split(","))
    )
    # Sort result with meaningful consolidation proposals at the top.
    candidates = candidates.sort_values(
        ["Incremental pooling gain", "Theoretical reduction", "Departure span (days)", "Origin", "Destination"],
        ascending=[False, False, True, True, True], kind="stable"
    ).reset_index(drop=True)
    return candidates, truncated, len(eligible), incomplete_lanes


def greedy_nonoverlapping_shortlist(candidates):
    """Heuristic illustrative mutually-exclusive set, not a global optimum."""
    if candidates.empty:
        return candidates.copy()
    eligible = candidates.loc[candidates["Incremental pooling gain"].gt(0)].sort_values(
        ["Incremental pooling gain", "Departure span (days)", "Candidate ID"],
        ascending=[False, True, True], kind="stable"
    )
    used = set()
    selected = []
    for _, row in eligible.iterrows():
        members = {int(s.strip()) for s in row["Source rows"].split(",")}
        if used.isdisjoint(members):
            used.update(members)
            selected.append(row["Candidate ID"])
    return eligible.loc[eligible["Candidate ID"].isin(selected)].copy()


@st.cache_data(show_spinner="Reading supplementary historical workbook…")
def _cached_load(blob):
    return load_capacity_workbook(blob)


def _bar_chart_top(d, key, value, count=12):
    chart = d.groupby(key, dropna=False)[value].sum().sort_values(ascending=False).head(count)
    if not chart.empty:
        st.bar_chart(chart, height=290)
    else:
        st.info("No data for this chart under the selected filters.")


def run_capacity_dashboard():
    """Render as one selectable mode inside the user's existing application."""
    st.title("Historical Capacity & Consolidation Opportunity Screening")
    st.caption("Version 8.1 · Unique freight-job coverage KPI · Container-reduction breakdown")
    st.caption("Supplementary historical dataset · Independent analysis · No shipment-level cross-dataset joins")
    st.info(
        "Volume and route/date screening indicators are exploratory only. They do not prove "
        "cargo readiness, physical loading feasibility, achieved container reduction, "
        "logistics savings or 90% on-shelf availability."
    )
    uploaded = st.file_uploader(
        "Upload supplementary workbook (.xlsx) containing 'Raw consol Shipments'",
        type=["xlsx"], key="supplementary_capacity_upload"
    )
    if uploaded is None:
        st.write("Upload `AUT Data.xlsx` to view historical capacity and physical configuration-screening evidence.")
        return
    try:
        data, summaries = _cached_load(uploaded.getvalue())
    except Exception as exc:
        st.error(f"The supplementary workbook could not be processed: {exc}")
        return

    st.success(f"Loaded {len(data):,} freight-job source rows; no duplicate rows were automatically removed.")
    with st.expander("Filters", expanded=True):
        # Continuous date range uses actual departure dates, not the Year Qtr labels.
        valid_dates = data["Departure Date"].dropna()
        if valid_dates.empty:
            st.error("No valid actual departure dates in the uploaded workbook.")
            return
        first_date = valid_dates.min().date()
        last_date = valid_dates.max().date()
        if first_date == last_date:
            start_date = end_date = first_date
            st.caption(f"Only one departure date available: {first_date:%d %b %Y}")
        else:
            start_date, end_date = st.slider(
                "Actual departure date range (drag either end)",
                min_value=first_date,
                max_value=last_date,
                value=(first_date, last_date),
                format="DD MMM YYYY",
                key="cap_date_range",
            )
        st.caption("Filters all dashboard tabs by actual departure date, inclusive. "
                   "Rows without a valid departure date are excluded from date-filtered results.")

        f1, f2, f3 = st.columns(3)
        def choices(s):
            return ["All"] + sorted(x for x in s.dropna().unique().tolist() if str(x).strip())
        with f1:
            destination = st.selectbox("Destination", choices(data["Destination"]), key="cap_destination")
            origin = st.selectbox("Origin", choices(data["Origin"]), key="cap_origin")
        with f2:
            mode = st.selectbox("Container mode", choices(data["Container Mode"]), key="cap_mode")
            supplier = st.selectbox("Anonymised supplier", choices(data["Supplier Number"]), key="cap_supplier")
        with f3:
            carrier = st.selectbox("Carrier", choices(data["Carrier Name"]), key="cap_carrier")

    view = data.loc[data["Departure Date"].dt.date.between(start_date, end_date)].copy()
    for selected, field in [(origin, "Origin"), (destination, "Destination"),
                            (supplier, "Supplier Number"), (mode, "Container Mode"), (carrier, "Carrier Name")]:
        if selected != "All":
            view = view[view[field].eq(selected)]
    if view.empty:
        st.warning("No rows satisfy the selected filters.")
        return

    overview, quality, capacity, screening, forward = st.tabs([
        "Overview", "Data quality", "Capacity",
        "Opportunity screening", "Forward-model inputs",
    ])

    with overview:
        a, b, c, d = st.columns(4)
        a.metric("Freight-job rows", f"{len(view):,}")
        b.metric("Recorded cargo volume", f"{view['Total m³'].sum():,.0f} m³")
        c.metric("Recorded cargo weight", f"{view['Total ActWt KG'].sum() / 1000:,.1f} t")
        d.metric("Derived TEU", f"{view['Derived TEU'].sum():,.0f}")
        st.caption("Counts and totals refer to filtered source rows, not distinct uniquely identified vessel shipments.")
        left, right = st.columns(2)
        with left:
            st.markdown("**Monthly reported cargo volume (actual departure month)**")
            monthly = view.dropna(subset=["Month"]).groupby("Month")["Total m³"].sum()
            if not monthly.empty:
                st.line_chart(monthly, height=290)
            else:
                st.info("No usable departure dates for monthly trend.")
        with right:
            st.markdown("**Top origin ports by recorded cargo m³**")
            _bar_chart_top(view, "Origin", "Total m³")
        left, right = st.columns(2)
        with left:
            st.markdown("**Reported container equipment counts (40-foot subtype unknown)**")
            st.bar_chart(pd.Series({"20-foot": view["Total 20s"].sum(),
                                    "40-foot": view["Total 40s"].sum()}), height=270)
        with right:
            st.markdown("**Top corridors by freight-job rows**")
            corridors = (view.assign(Corridor=view["Origin"] + " → " + view["Destination"])
                         .groupby("Corridor").size().sort_values(ascending=False).head(12))
            st.bar_chart(corridors, height=270)
        st.markdown("**Freight-job source records**")
        cols = ["Source Row", "Departure Date", "Arrival Date", "Origin", "Destination",
                "Supplier Number", "Container Mode", "Total 20s", "Total 40s",
                "Total m³", "Total ActWt KG", "Equipment Configuration", "Carrier Name"]
        st.dataframe(view[cols], use_container_width=True, hide_index=True, height=350)

    with quality:
        st.subheader("Data audit — filtered source rows")
        st.caption("Dashboard v8.1 | Visible container-reduction breakdown | Fixed-destination configuration screening, selectable capacity assumptions and detailed FCL exception tables")
        st.dataframe(data_quality(view), use_container_width=True, hide_index=True)

        duplicates = view.drop(columns=["Source Row", "Month", "Capacity Eligible"],
                               errors="ignore").duplicated(keep=False)
        st.metric("Exactly repeated processed records (not deleted)", f"{int(duplicates.sum()):,}")
        st.warning("This workbook does not provide a verified common shipment identifier to join to the first historical export. Airport-labelled origins paired with FCL equipment are flagged for verification.")
        st.markdown("#### Detailed exception records")
        st.caption("Open each section to inspect original Excel rows. The row number starts at 2 "
                   "because row 1 contains the worksheet headers.")
        # Detailed audits: these use the SAME filtered rows as the quality counts.
        # Preserve the original source row so users can find each case in Excel.
        audit_columns = [
            "Source Row", "Year Qtr", "Departure Date", "Arrival Date",
            "Container Mode", "Job Type", "Port of Origin", "Origin",
            "Port of Destination", "Destination", "Supplier Number",
            "Carrier Name", "Total 20s", "Total 40s", "Containers",
            "Total TEU", "Derived TEU", "Total m³", "Total ActWt KG",
            "HAZMAT",
        ]
        zero_container_rows = view.loc[
            view["Container Mode"].eq("FCL") & view["Containers"].eq(0)
        ].copy()
        airport_label_rows = view.loc[
            view["Container Mode"].eq("FCL")
            & view["Origin"].str.contains(r"\b(?:APT|AIRPORT)\b", case=False, na=False)
        ].copy()

        with st.expander(
            f"FCL with zero reported containers — {len(zero_container_rows):,} records",
            expanded=True,
        ):
            st.caption(
                "These source rows are marked FCL but have Total 20s + Total 40s = 0. "
                "This may be incomplete equipment reporting or another source-data issue; "
                "it does not establish that no containers physically moved."
            )
            if zero_container_rows.empty:
                st.success("No cases under the current filters.")
            else:
                st.dataframe(
                    zero_container_rows[audit_columns],
                    use_container_width=True, hide_index=True, height=320,
                )
                st.download_button(
                    "Download zero-container FCL records (CSV)",
                    data=zero_container_rows[audit_columns].to_csv(index=False).encode("utf-8-sig"),
                    file_name="fcl_zero_container_review.csv", mime="text/csv",
                    key="cap_zero_container_export",
                )

        zero_volume_rows = view.loc[
            view["Container Mode"].eq("FCL")
            & view["Containers"].gt(0)
            & view["Total m³"].eq(0)
        ].copy()
        with st.expander(
            f"FCL with zero recorded cargo volume — {len(zero_volume_rows):,} records",
            expanded=False,
        ):
            st.caption(
                "These FCL jobs have one or more reported containers but 0 m³ recorded. "
                "They are excluded from capacity-ratio screening to prevent missing "
                "or unrecorded cargo volumes appearing as 0% loading."
            )
            if zero_volume_rows.empty:
                st.success("No cases under the current filters.")
            else:
                st.dataframe(
                    zero_volume_rows[audit_columns],
                    use_container_width=True, hide_index=True, height=320,
                )
                st.download_button(
                    "Download zero-volume FCL records (CSV)",
                    data=zero_volume_rows[audit_columns].to_csv(index=False).encode("utf-8-sig"),
                    file_name="fcl_zero_cargo_volume_review.csv", mime="text/csv",
                    key="cap_zero_volume_export",
                )

        with st.expander(
            f"FCL with airport-labelled origin — {len(airport_label_rows):,} records",
            expanded=False,
        ):
            st.caption(
                "Origins containing 'APT' or 'AIRPORT' while Container Mode = FCL. "
                "The label is suspicious but does not prove air transport. "
                "Keep the original port text for validation with the data owner."
            )
            if airport_label_rows.empty:
                st.success("No cases under the current filters.")
            else:
                st.markdown("**Original airport-labelled origin values**")
                counts = (
                    airport_label_rows.groupby("Port of Origin", dropna=False)
                    .size().rename("FCL records")
                    .sort_values(ascending=False).reset_index()
                )
                st.dataframe(counts, use_container_width=True, hide_index=True)
                st.markdown("**Individual freight-job records**")
                st.dataframe(
                    airport_label_rows[audit_columns],
                    use_container_width=True, hide_index=True, height=400,
                )
                st.download_button(
                    "Download airport-labelled FCL records (CSV)",
                    data=airport_label_rows[audit_columns].to_csv(index=False).encode("utf-8-sig"),
                    file_name="fcl_airport_origin_review.csv", mime="text/csv",
                    key="cap_airport_origin_export",
                )

        st.caption(
            "All detailed tables respect the date, origin, destination, supplier, mode and carrier filters. "
            "The same source row can appear in both tables."
        )
        issues = view.loc[
            view["Ratio HC baseline"].gt(1) | view["Calculated Transit Days"].lt(0)
            | (view["Total TEU"].notna() & view["Total TEU"].ne(view["Derived TEU"])),
            ["Source Row", "Origin", "Destination", "Total 20s", "Total 40s",
             "Total m³", "Ratio HC baseline", "Ratio GP sensitivity", "Total TEU", "Derived TEU", "Calculated Transit Days"]
        ]
        with st.expander("Rows requiring further review"):
            st.dataframe(issues, use_container_width=True, hide_index=True)
        with st.expander("Original aggregate / monthly summaries (reference only)"):
            st.caption("These sheets may use different reporting periods. They are not added to raw-job totals.")
            for name, sheet in summaries.items():
                st.markdown(f"**{name}**")
                st.dataframe(sheet, use_container_width=True, hide_index=True)

    with capacity:
        st.subheader("Cargo volume versus nominal container capacity")
        st.caption(
            "Choose the equipment configuration recorded in this dataset, then the "
            "assumed 40-foot subtype. The data identify 20-foot versus 40-foot counts "
            "but do NOT identify whether a particular 40-foot container was 40GP or 40HC. "
            "20GP is modelled as 33 m³; 40HC as 76 m³; 40GP as 67 m³. "
            "These ratios are nominal cargo cube divided by nominal container cube, "
            "not measured physical utilisation."
        )

        select_left, select_right = st.columns(2)
        with select_left:
            selected_configuration = st.radio(
                "Reported equipment configuration",
                ["All FCL", "20GP only", "40-foot only", "Mixed 20GP + 40-foot"],
                index=0,
                key="cap_capacity_configuration_v5",
                help="Selects records by 20-foot and 40-foot unit counts. "
                     "It does not establish the subtype of 40-foot equipment.",
            )
        with select_right:
            selected_40ft = st.radio(
                "Assumed capacity for each reported 40-foot unit",
                ["40HC · 76 m³ (baseline)", "40GP · 67 m³ (sensitivity)"],
                index=0,
                disabled=(selected_configuration == "20GP only"),
                key="cap_40foot_capacity_v5",
                help="Both options analyse the SAME reported 40-foot freight jobs. "
                     "Only the assumed capacity changes. 20GP-only jobs always use 33 m³ per unit.",
            )
        selected_is_hc = selected_40ft.startswith("40HC")
        selected_cap_40 = CAP_40_HC if selected_is_hc else CAP_40_GP
        selected_name = "40HC baseline" if selected_is_hc else "40GP sensitivity"
        if selected_configuration == "20GP only":
            st.info("This selection contains only 20GP equipment. "
                    "Capacity is 33 m³ per reported 20-foot unit; no 40-foot assumption is needed.")
        else:
            st.info(f"Viewing {selected_configuration.lower()} with {selected_name}: "
                    f"{selected_cap_40:.0f} m³ per reported 40-foot unit. "
                    "This is an assumption, not a confirmed subtype.")

        eligible_all = view.loc[view["Capacity Eligible"]].copy()
        applicable = eligible_all.copy()
        if selected_configuration != "All FCL":
            applicable = applicable.loc[
                applicable["Equipment Configuration"].eq(selected_configuration)
            ].copy()

        # The selector changes only this Capacity tab. Other historical tabs
        # still use the shared date, route, supplier, mode and carrier filters.
        if applicable.empty:
            st.warning("No FCL freight jobs with positive cargo volume and valid "
                       "equipment counts satisfy this equipment selection.")
        else:
            applicable["Assumed container capacity (m³)"] = (
                applicable["Total 20s"] * CAP_20
                + applicable["Total 40s"] * selected_cap_40
            )
            applicable["Cargo-volume ratio"] = (
                applicable["Total m³"] / applicable["Assumed container capacity (m³)"]
            )
            threshold_pct = st.slider(
                "Low cargo-volume ratio threshold (%)", 30, 95, 85, 5,
                key="cap_volume_threshold_v5",
                help="Screening only: the threshold is user-selected and is not a "
                     "validated minimum loading target or proof of consolidatability.",
            )
            threshold = threshold_pct / 100
            applicable["Review classification"] = "At/above threshold"
            applicable.loc[
                applicable["Cargo-volume ratio"].lt(threshold),
                "Review classification",
            ] = "Below threshold — investigate"
            applicable.loc[
                applicable["Cargo-volume ratio"].gt(1.0),
                "Review classification",
            ] = "Above nominal capacity — check data"
            below_count = int(applicable["Cargo-volume ratio"].lt(threshold).sum())
            above_count = int(applicable["Cargo-volume ratio"].gt(1.0).sum())

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("FCL freight jobs analysed", f"{len(applicable):,}")
            k2.metric("Median cargo-volume ratio",
                      f"{100 * applicable['Cargo-volume ratio'].median():.1f}%")
            k3.metric(f"Below {threshold_pct}% threshold", f"{below_count:,}")
            k4.metric("Share below threshold",
                      f"{100 * below_count / len(applicable):.1f}%")
            st.caption(
                f"'Median' is the middle job-level ratio in this selection (not the "
                f"average or a share of physically available space). "
                f"The {below_count:,} below-threshold jobs are REVIEW CANDIDATES, "
                f"not validated consolidation opportunities. "
                f"{above_count:,} jobs exceed assumed nominal volume and need a data/equipment check."
            )

            st.markdown("**Freight jobs by screening classification**")
            classes = [
                "Below threshold — investigate",
                "At/above threshold",
                "Above nominal capacity — check data",
            ]
            classification_counts = (applicable["Review classification"]
                                     .value_counts().reindex(classes, fill_value=0))
            breakdown = classification_counts.rename_axis("Classification").reset_index(name="Freight jobs")
            breakdown["Share of selected jobs (%)"] = (
                100 * breakdown["Freight jobs"] / len(applicable)
            ).round(1)
            st.dataframe(breakdown, use_container_width=True, hide_index=True)

            st.markdown("**Distribution of cargo-volume ratios**")
            ratio_bins = [float("-inf"), .50, .60, .70, .80, .90, 1.00, float("inf")]
            ratio_labels = [
                "Below 50%", "50–<60%", "60–<70%", "70–<80%",
                "80–<90%", "90–<100%", "100% or more",
            ]
            ratio_band = pd.cut(
                applicable["Cargo-volume ratio"],
                bins=ratio_bins, labels=ratio_labels,
                right=False, include_lowest=True,
            )
            band_counts = ratio_band.value_counts(sort=False).reindex(ratio_labels, fill_value=0)
            st.bar_chart(band_counts, height=300)
            st.caption("Each bar counts freight JOBS, not containers. "
                       "A 100%+ value may reflect incorrect equipment coding, "
                       "reported volume or limitations of nominal-volume assumptions.")

            if selected_configuration == "All FCL":
                st.markdown("**Equipment configuration breakdown**")
                group_summary = applicable.groupby("Equipment Configuration", sort=False).agg(
                    **{
                        "Freight jobs": ("Source Row", "count"),
                        "Cargo volume (m³)": ("Total m³", "sum"),
                        "20-foot units": ("Total 20s", "sum"),
                        "40-foot units": ("Total 40s", "sum"),
                        "Median ratio (%)": ("Cargo-volume ratio", lambda x: round(100 * x.median(), 1)),
                        "Below threshold (%)": ("Cargo-volume ratio", lambda x: round(100 * x.lt(threshold).mean(), 1)),
                    }
                ).reset_index()
                st.dataframe(group_summary.round(2), use_container_width=True, hide_index=True)

            st.markdown("**Individual freight-job calculations**")
            applicable["Ratio (%)"] = (100 * applicable["Cargo-volume ratio"]).round(1)
            detail_cols = [
                "Source Row", "Departure Date", "Origin", "Destination",
                "Supplier Number", "Equipment Configuration", "Total 20s", "Total 40s",
                "Total m³", "Total ActWt KG", "Assumed container capacity (m³)",
                "Ratio (%)", "Review classification",
            ]
            detail = applicable[detail_cols].copy()
            detail["Assumed 40-foot type"] = (
                "Not applicable — 20GP only"
                if selected_configuration == "20GP only"
                else selected_name
            )
            st.dataframe(detail, use_container_width=True, hide_index=True, height=400)
            st.download_button(
                "Download capacity screening details (CSV)",
                data=detail.to_csv(index=False).encode("utf-8-sig"),
                file_name="capacity_selected_equipment_analysis.csv",
                mime="text/csv", key="cap_screen_export_v5",
            )
            st.warning(
                "A low nominal-volume ratio alone does not mean a freight job can be "
                "consolidated. Feasible container reduction still requires compatible "
                "cargo-ready dates, cargo dimensions and loading constraints, payload "
                "weight, destination, all incremental costs and OSA ≥90% verification."
            )

        excluded_zero_vol = int((
            view["Container Mode"].eq("FCL") & view["Containers"].gt(0)
            & view["Total m³"].eq(0)
        ).sum())
        if excluded_zero_vol:
            st.caption(
                f"Data-quality exclusion: {excluded_zero_vol:,} FCL rows with positive "
                "container counts but 0 m³ recorded cargo volume are omitted from "
                "this ratio analysis. Review them under Data quality."
            )

    with screening:
        st.subheader("Historical consolidation configurations — fixed destination")
        st.caption(
            "Automatically screens ALL origin–destination corridors in the selected data. "
            "Every proposed group must retain the SAME origin and SAME destination: "
            "Auckland and Lyttelton are never pooled or reallocated. Route filters below "
            "are optional tools for examining results, not required inputs."
        )
        st.caption(
            "Eligibility excludes non-FCL, airport-labelled origins, HAZMAT, "
            "missing/zero volume or cargo weight, invalid equipment, and "
            "volume exceeding the assumed 40HC nominal capacity. "
            "All excluded source rows remain available in the Data quality/Overview tabs."
        )
        st.warning(
            "Outputs are THEORETICAL GROUP-LEVEL configurations. Actual departure "
            "does not establish cargo-ready date; cargo dimensions, loading distribution, "
            "verified container payload, customs rules and OSA are unverified. "
            "A passing combined volume/weight check is necessary, not sufficient, "
            "for a workable loading plan. Overlapping candidate reductions are NOT additive."
        )
        p1, p2, p3 = st.columns(3)
        with p1:
            days = st.selectbox(
                "Maximum departure-date span (days)", [7, 14, 21], index=1,
                key="cap_screen_gap_v7",
            )
        with p2:
            group_size = st.selectbox(
                "Freight jobs per group", [2, 3, 4], index=0,
                key="cap_group_size_v7",
                help="Screen all routes automatically; groups of 3 or 4 may be limited "
                     "by a per-corridor safety cap to keep Streamlit responsive.",
            )
        with p3:
            assumed_type = st.selectbox(
                "Assumed 40-foot type", ["40HC", "40GP"], index=0,
                key="cap_config_40ft_v7",
                help="Supplementary data do not distinguish 40GP from 40HC. "
                     "40HC is a baseline assumption, not an observed subtype.",
            )
        v1, v2, v3 = st.columns(3)
        with v1:
            usable_pct = st.slider(
                "Usable nominal volume (%)", min_value=75, max_value=100,
                value=100, step=5, key="cap_usable_pct_v7",
                help="100% is an idealised volume-only upper bound; lower selections "
                     "allow for loading inefficiency. Not a measured stowage factor.",
            )
        with v2:
            max_20_t = st.number_input(
                "Assumed 20GP cargo payload (tonnes)", min_value=1.0,
                max_value=35.0, value=28.0, step=1.0, key="cap_20_payload_v7",
            )
        with v3:
            max_40_t = st.number_input(
                "Assumed 40-foot cargo payload (tonnes)", min_value=1.0,
                max_value=35.0, value=26.0, step=1.0, key="cap_40_payload_v7",
            )
        st.caption(
            "The payload values are configurable screening assumptions, not verified "
            "equipment certifications. Existing 40-foot equipment subtype is unknown. "
            "The 'proposed' configuration minimises container COUNT only—not cost."
        )
        with st.spinner("Testing shared-route historical groups and possible equipment configurations…"):
            groups, truncated, eligible_count, cut_lanes = screen_configuration_groups(
                view, window_days=days, group_size=group_size,
                forty_type=assumed_type, usable_fraction=usable_pct/100,
                payload_20kg=max_20_t*1000, payload_40kg=max_40_t*1000,
            )
        if truncated:
            st.error(
                "Search cap reached in one or more corridors (or overall). "
                f"Affected/partially searched corridors: {cut_lanes}. The candidate "
                "set is INCOMPLETE. Narrow the actual-departure range or filter a "
                "corridor in the global filters, then rerun. Do not extrapolate totals."
            )
        if groups.empty:
            st.metric("Eligible FCL source rows", f"{eligible_count:,}")
            st.info("No compatible freight-job groups within the selected date span.")
        else:
            origins = ["All"] + sorted(groups["Origin"].unique().tolist())
            f1, f2, f3 = st.columns(3)
            with f1:
                filter_origin = st.selectbox("Origin (optional results filter)", origins, key="cap_matrix_origin_v7")
            subset = groups if filter_origin == "All" else groups.loc[groups["Origin"].eq(filter_origin)]
            with f2:
                filter_destination = st.selectbox(
                    "Destination (optional results filter)",
                    ["All"] + sorted(subset["Destination"].unique().tolist()),
                    key="cap_matrix_destination_v7",
                )
            with f3:
                relationship = st.selectbox(
                    "Supplier relationship", ["All", "Same supplier", "Different suppliers", "Unknown supplier"],
                    key="cap_matrix_relation_v7",
                )
            filters1, filters2, filters3 = st.columns(3)
            with filters1:
                signal = st.selectbox(
                    "Configuration result",
                    ["All results", "Incremental pooling benefit only", "Equipment reconfiguration only — no pooling benefit",
                     "No theoretical count reduction", "Configuration or source-data review required"],
                    key="cap_matrix_signal_v7",
                )
            with filters2:
                exclude_dupes = st.checkbox(
                    "Hide groups containing possible duplicate source records", value=True,
                    key="cap_matrix_dedupe_v7",
                )
            with filters3:
                mechanism = st.selectbox(
                    "Potential mechanism", ["All", "Residual-capacity absorption (aggregate test)",
                      "Pool cargo into fewer containers (aggregate test)",
                      "Separate-job equipment reconfiguration only"],
                    key="cap_matrix_mechanism_v7",
                )
            selected = groups.copy()
            if filter_origin != "All":
                selected = selected.loc[selected["Origin"].eq(filter_origin)]
            if filter_destination != "All":
                selected = selected.loc[selected["Destination"].eq(filter_destination)]
            if relationship != "All":
                selected = selected.loc[selected["Supplier relationship"].eq(relationship)]
            if signal == "Incremental pooling benefit only":
                selected = selected.loc[selected["Incremental pooling gain"].gt(0)]
            elif signal != "All results":
                selected = selected.loc[selected["Review category"].eq(signal)]
            if exclude_dupes:
                selected = selected.loc[~selected["Possible duplicate input"]]
            if mechanism != "All":
                selected = selected.loc[selected["Possible mechanism"].eq(mechanism)]

           
            # Unique freight-job coverage: only positive incremental pooling gain,
            # AFTER applying the origin, destination, supplier relationship,
            # candidate-result, potential-mechanism and duplicate filters.
            pooling_groups = selected.loc[
                pd.to_numeric(selected["Incremental pooling gain"], errors="coerce").gt(0)
            ].copy()

            pooling_source_rows = {
                int(row_id.strip())
                for member_list in pooling_groups["Source rows"].dropna()
                for row_id in str(member_list).split(",")
                if row_id.strip()
            }
            distinct_pooling_jobs = len(pooling_source_rows)
            pooling_job_coverage = (
                100.0 * distinct_pooling_jobs / eligible_count
                if eligible_count else 0.0
            )

            st.markdown("#### Screening results")
            st.caption(
                f"Global actual-departure filter: "
                f"{start_date:%d %b %Y} – {end_date:%d %b %Y}. "
                "These counts are for the uploaded freight-job source rows, "
                "not confirmed individual vessel shipments."
            )

            # Preserve the existing four metrics in their original order.
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Eligible FCL source rows", f"{eligible_count:,}")
            k2.metric("Generated review groups", f"{len(groups):,}")
            k3.metric(
                "Pooling-benefit groups after filters", f"{len(pooling_groups):,}"
            )
            k4.metric("Displayed candidate groups", f"{len(selected):,}")

            # Dedicated, prominent second row: prevents the new KPI from being
            # hidden or squeezed when Streamlit narrows a five-column metric row.
            st.markdown("**Distinct freight jobs participating in pooling-benefit groups**")
            u1, u2 = st.columns(2)
            u1.metric(
                "Unique source freight jobs (after filters)",
                f"{distinct_pooling_jobs:,}",
            )
            u2.metric(
                "Share of all eligible FCL source rows",
                f"{pooling_job_coverage:.1f}%",
            )
            st.caption(
                "Calculated from the union of Source Row IDs across candidate groups "
                "with positive additional pooling reduction. All selected candidate filters "
                "apply, including supplier relationship and exclusion of possible duplicates. "
                "A freight job appearing in multiple groups counts once. "
                "The percentage denominator is all eligible FCL source rows under "
                "the global filters, not only jobs belonging to the selected supplier relationship. "
                "These are theoretical screening signals, not feasible or additive savings."
            )
            st.caption(
                "Incremental pooling gain compares a pooled configuration against "
                "reconfiguring the original jobs independently. Volume and weight "
                "checks alone do not verify stowage, readiness, cost or OSA."
            )

            st.markdown("### Container reduction — inspect a candidate")
            st.caption(
                "These figures show theoretical changes in CONTAINER COUNT, not confirmed "
                "physical loading feasibility or financial savings. Select any candidate "
                "to see exactly where its reduction comes from."
            )
            if selected.empty:
                st.info(
                    "No candidates remain after your filters. Select 'All results' "
                    "or relax other result filters to inspect more groups."
                )
            else:
                candidate = st.selectbox(
                    "Candidate ID — choose a freight-job group",
                    selected["Candidate ID"].tolist(),
                    key="cap_matrix_inspect_v8",
                )
                row = selected.loc[selected["Candidate ID"].eq(candidate)].iloc[0]
                current_n = int(row["Existing containers"])
                separate_raw = row["Separately optimised container count"]
                pooled_raw = row["Theoretical containers needed"]
                separate_n = int(separate_raw) if pd.notna(separate_raw) else None
                pooled_n = int(pooled_raw) if pd.notna(pooled_raw) else None

                st.markdown("**Recorded → separate reconfiguration → pooling**")
                r1, r2, r3 = st.columns(3)
                r1.metric("1 · Historically recorded", f"{current_n} containers")
                r2.metric("2 · Optimised individually",
                          f"{separate_n} containers" if separate_n is not None else "Unresolved")
                r3.metric("3 · Optimised as a group",
                          f"{pooled_n} containers" if pooled_n is not None else "Unresolved")
                st.markdown("**Where could the reduction come from?**")
                a1, a2, a3 = st.columns(3)
                equip_gain = row["Equipment-only count improvement"]
                pool_gain = row["Incremental pooling gain"]
                total_gain = row["Theoretical reduction"]
                a1.metric("Equipment-only reduction",
                          str(int(equip_gain)) if pd.notna(equip_gain) else "Unverified",
                          help="Recorded count minus the total number needed if each job is reconfigured separately.")
                a2.metric("Additional reduction FROM POOLING",
                          str(int(pool_gain)) if pd.notna(pool_gain) else "Unverified",
                          help="Separately optimised count minus the pooled configuration's count. This is the consolidation-specific signal.")
                a3.metric("Total reduction vs recorded",
                          str(int(total_gain)) if pd.notna(total_gain) else "Unverified",
                          help="Recorded count minus the pooled configuration's count. It includes any equipment-only reduction.")
                if separate_n is not None and pooled_n is not None:
                    if int(pool_gain) > 0:
                        st.success(
                            f"**Additional pooling signal: {int(pool_gain)} fewer container(s)** "
                            "than reconfiguring the freight jobs independently. "
                            "Still conditional on cargo readiness and physical loading."
                        )
                    elif int(equip_gain) > 0:
                        st.warning(
                            "**Equipment-only improvement:** the same theoretical container "
                            "reduction is achievable by changing each freight job's "
                            "equipment without pooling them. Do not credit this improvement "
                            "to consolidation."
                        )
                    else:
                        st.info(
                            "**No theoretical container-count reduction** under the selected "
                            "capacity and payload assumptions."
                        )
                else:
                    st.warning("No supported configuration found with the chosen capacity and payload assumptions.")

                st.write(f"**Current equipment:** {row['Existing configuration']}")
                st.write(f"**Proposed pooled equipment:** {row['Proposed configuration']}")
                st.caption(
                    f"Route: {row['Origin']} → {row['Destination']} · "
                    f"Departure span: {row['Departure span (days)']} day(s) · "
                    f"Group cargo: {row['Combined cargo m³']:,.2f} m³ / "
                    f"{row['Combined cargo kg']:,.1f} kg · "
                    f"Review category: {row['Review category']}"
                )

                with st.expander("View original freight-job records for this candidate", expanded=False):
                    refs = [int(x.strip()) for x in row["Source rows"].split(",")]
                    details = view.loc[view["Source Row"].isin(refs)].sort_values("Source Row")
                    st.dataframe(details[[
                        "Source Row", "Departure Date", "Arrival Date", "Origin", "Destination",
                        "Supplier Number", "Total 20s", "Total 40s", "Total m³",
                        "Total ActWt KG", "Carrier Name", "HAZMAT",
                    ]], use_container_width=True, hide_index=True)
                    if row["Potential absorbing source rows"]:
                        st.caption(
                            "Possible receiver by aggregate capacity: source row(s) "
                            f"{row['Potential absorbing source rows']}; not a verified loading plan."
                        )
                    st.info(
                        "The model retains the existing destination, cannot prove that cargo "
                        "was ready to ship together, and does not model SKU-level loading, "
                        "cost or on-shelf availability."
                    )

            st.markdown("### Consolidation opportunity matrix — reductions first")
            st.caption(
                "The reduction columns are deliberately on the LEFT so they remain "
                "visible without scrolling across the full matrix. "
                "All candidate groups may overlap; do not add their gains together."
            )
            cols = [
                "Candidate ID", "Incremental pooling gain", "Equipment-only count improvement",
                "Theoretical reduction", "Existing containers",
                "Separately optimised container count", "Theoretical containers needed",
                "Existing configuration", "Proposed configuration", "Review category",
                "Origin", "Destination", "Group size", "Source rows",
                "Departure span (days)", "Supplier relationship", "Supplier IDs",
                "Combined cargo m³", "Combined cargo kg", "Possible mechanism",
                "Overlaps other candidates", "Possible duplicate input",
            ]
            display_names = {
                "Incremental pooling gain": "Additional reduction from pooling",
                "Equipment-only count improvement": "Equipment-only reduction",
                "Theoretical reduction": "Total potential reduction",
                "Existing containers": "Recorded containers",
                "Separately optimised container count": "Optimised separately",
                "Theoretical containers needed": "Optimised pooled",
            }
            st.dataframe(
                selected[cols].rename(columns=display_names),
                use_container_width=True, hide_index=True, height=450,
            )
            st.download_button(
                "Download opportunity matrix with reduction breakdown (CSV)",
                data=selected[cols].rename(columns=display_names).to_csv(index=False).encode("utf-8-sig"),
                file_name="historical_consolidation_reduction_matrix.csv",
                mime="text/csv", key="cap_matrix_export_v8",
            )

            st.markdown("**Corridor-level review evidence**")
            if selected.empty:
                st.info("No groups remain after the selected result filters.")
            else:
                corridor = selected.groupby(["Origin", "Destination"], as_index=False).agg(
                    **{
                        "Displayed groups": ("Candidate ID", "count"),
                        "Pooling-gain groups": ("Incremental pooling gain", lambda x: int(x.gt(0).sum())),
                        "Median date span (days)": ("Departure span (days)", "median"),
                    }
                ).sort_values(["Pooling-gain groups", "Displayed groups"], ascending=False)
                st.dataframe(corridor, use_container_width=True, hide_index=True)
                st.caption(
                    "These are counts of overlapping candidate alternatives—not verified "
                    "shipments to consolidate or container reductions to sum."
                )

                with st.expander("Optional: heuristic non-overlapping pooling shortlist"):
                    shortlist = greedy_nonoverlapping_shortlist(selected)
                    st.metric("Disjoint review groups in shortlist", f"{len(shortlist):,}")
                    st.dataframe(shortlist[cols], use_container_width=True, hide_index=True)
                    st.warning(
                        "This is only a GREEDY ILLUSTRATION of incremental pooling gains "
                        "using source-row exclusivity, "
                        "not a globally optimal plan. It ignores operational readiness and "
                        "may be incomplete when search caps apply. Do not interpret the sum "
                        "of theoretical reductions as validated historical savings."
                    )

    with forward:
        st.subheader("Evidence for selecting a bounded pilot")
        st.write("The table is an aggregate of the supplementary dataset only. Use it alongside, not as a shipment-level join to, the first dataset's supplier/SKU screening.")
        summary = lane_summary(view)
        st.dataframe(summary.round(2), use_container_width=True, hide_index=True, height=420)
        st.download_button("Download corridor evidence (CSV)",
                           data=summary.to_csv(index=False).encode("utf-8-sig"),
                           file_name="historical_capacity_corridor_evidence.csv", mime="text/csv",
                           key="cap_export_lanes")
        st.markdown("**Forward-planning input implications**")
        st.write(
            "Use corridor frequency and cargo-profile distributions to shortlist pilot flows; "
            "use nominal equipment capacity as a *configurable assumption*. "
            "Future cost comparisons belong in the separate forward-planning model. "
            "Future planning still requires supplier-ready dates, "
            "SKU-level loading dimensions or verified cargo cube, demand, inventory, "
            "lead-time rules and a way to test OSA ≥90%."
        )
        st.caption("Original aggregate and TEU-by-financial-month figures are reference information only; their date ranges may not match this filtered raw freight-job sample.")
