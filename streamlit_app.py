"""Client-export-native historical shipping dashboard (no CBM/cost requirements)."""
from __future__ import annotations

import pandas as pd
import streamlit as st
import altair as alt

from analysis_engine import (
    load_export, screen_pairs, screen_groups, eligible_bookings,
    SHIP_SHEET, PO_SHEET,
)

st.set_page_config(
    page_title="Historical Shipment Screening | Prototype",
    page_icon="📦",
    layout="wide",
)

from capacity_dashboard import run_capacity_dashboard

dashboard_mode = st.sidebar.radio(
    "Historical analysis view",
    [
        "Shipment & supplier analysis",
        "Capacity & freight economics"
    ],
    index=0
)

if dashboard_mode == "Capacity & freight economics":
    run_capacity_dashboard()
    st.stop()

st.title("Historical Shipment Analysis & Consolidation Screening")
st.caption("Historical shipment analysis and consolidation screening | Prototype — No CBM or logistics cost data")
st.info(
    "**S0 = actual historical shipping arrangements.** This application identifies "
    "route/date-compatible **review candidates** only. It does not establish available "
    "container space, achievable consolidation, logistics savings, or OSA compliance."
)


uploaded = st.file_uploader("Upload cleaned excel file (.xlsx)", type=["xlsx"])
if uploaded is None:
    st.write("Upload the original workbook to view the historical dashboard and screening results.")
    st.stop()


@st.cache_data(show_spinner="Reading and validating the original ERP export…")
def cached_import(data: bytes):
    return load_export(data)


try:
    result = cached_import(uploaded.getvalue())
except Exception as exc:
    st.error(f"The workbook could not be processed: {exc}")
    st.stop()

ship = result["shipping"]
po = result["po"]
bookings = result["bookings"]
containers = result["booking_containers"]
supplier_table = result["supplier_summary"]
qa = result["quality_summary"]

st.success("Workbook processed. Original source rows have been preserved.")


overview, quality, suppliers_tab, sku_tab, screening, methodology = st.tabs([
    "Historical dashboard",
    "Data quality",
    "Suppliers & purchasing groups",
    "SKU & NI/SI Allocation",
    "Consolidation screening",
    "Definitions & limitations",
])


with overview:
    st.subheader("Historical baseline — S0")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Booking references (Consol)", f"{len(bookings):,}")
    m2.metric("Sub-shipment records", f"{len(ship):,}")
    m3.metric("Physical container assignments", f"{len(containers):,}")
    m4.metric("PO/SKU rows", f"{len(po):,}")

    a1, a2, a3 = st.columns(3)
    a1.metric("FCL bookings", f"{int(bookings['Mode'].eq('FCL').sum()):,}")
    a2.metric("LCL bookings", f"{int(bookings['Mode'].eq('LCL').sum()):,}")
    a3.metric("Air bookings", f"{int(bookings['Mode'].eq('AIR').sum()):,}")

    st.caption(
        "Container assignments are distinct by (Consol, Container ID). "
        "A physical container number reused on another booking is a separate historical movement."
    )

    left, right = st.columns(2)
    with left:
        st.markdown("**Historical bookings per month**")
        month_field = st.radio(
            "Date basis", ["Freight Month", "ETD"], horizontal=True,
            help="Freight Month is the export's reporting period; ETD is the recorded departure date.",
        )
        months = bookings[[month_field, "Consol"]].dropna().copy()
        months["Month"] = months[month_field].dt.to_period("M").dt.to_timestamp()
        monthly = months.groupby("Month")["Consol"].nunique().rename("Bookings")
        if not monthly.empty:
            st.line_chart(monthly, height=270)
        else:
            st.warning("No valid dates for this chart.")
    with right:
        st.markdown("**Historical transport/container modes**")
        mode_counts = bookings["Mode"].value_counts().rename("Bookings")
        st.bar_chart(mode_counts, height=270)

    left, right = st.columns(2)
    with left:
        st.markdown("**Distinct container assignments by equipment type**")
        type_counts = (
            containers["Container Type"].value_counts().rename("Containers")
            if not containers.empty else pd.Series(dtype=int)
        )
        st.bar_chart(type_counts, height=280)
    with right:
       
        st.markdown("**Top 12 historical shipping lanes**")

        lanes = (
            bookings.groupby(["Origin", "Destination"])["Consol"]
            .nunique()
            .sort_values(ascending=False)
            .head(12)
        )

        lane_chart_data = lanes.reset_index(name="Bookings")

        lane_chart_data["Lane"] = (
            lane_chart_data["Origin"]
            + " → "
            + lane_chart_data["Destination"]
        )

        lane_chart = alt.Chart(lane_chart_data).mark_bar().encode(
            x=alt.X(
                "Lane:N",
                sort=alt.SortField(
                    field="Bookings",
                    order="descending"
                ),
                axis=alt.Axis(
                    title=None,
                    labelAngle=-65,
                    labelLimit=130
                )
            ),
            y=alt.Y(
                "Bookings:Q",
                title="Historical bookings"
            ),
            tooltip=[
                alt.Tooltip("Lane:N"),
                alt.Tooltip("Bookings:Q")
            ]
        ).properties(height=280)

        st.altair_chart(
            lane_chart,
            use_container_width=True
        )


    # CHINA VS OTHER ORIGINS — HISTORICAL BOOKINGS

    st.markdown("**Historical booking concentration by origin**")

    # Read the original country classification
    country_data = ship[
        ["Consol", "China/Other"]
    ].copy()

    # Standardise country classifications
    country_data["Origin Group"] = (
        country_data["China/Other"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
        .map({
            "china": "China",
            "other": "Other origins",
            "taiwan": "Other origins"
        })
        .fillna("Unknown")
    )

    # Create one country classification per booking
    booking_country = (
        country_data.groupby("Consol")["Origin Group"]
        .agg(
            lambda x: (
                x.iloc[0]
                if x.nunique() == 1
                else "Mixed / Unknown"
            )
        )
        .reset_index()
    )

    # Count unique historical bookings
    country_counts = (
        bookings[["Consol"]]
        .merge(booking_country, on="Consol", how="left")
        ["Origin Group"]
        .fillna("Unknown")
        .value_counts()
        .rename_axis("Origin Group")
        .reset_index(name="Bookings")
    )

    country_counts["Share (%)"] = (
        country_counts["Bookings"]
        / country_counts["Bookings"].sum()
        * 100
    )

    # Add percentages to legend labels
    country_counts["Chart Label"] = country_counts.apply(
        lambda row: (
            f"{row['Origin Group']} "
            f"({row['Share (%)']:.1f}%)"
        ),
        axis=1
    )

    # Display pie chart
    pie_chart = alt.Chart(country_counts).mark_arc().encode(
        theta=alt.Theta(
            "Bookings:Q",
            title="Historical bookings"
        ),
        color=alt.Color(
            "Chart Label:N",
            title="Origin group"
        ),
        tooltip=[
            alt.Tooltip("Origin Group:N"),
            alt.Tooltip("Bookings:Q"),
            alt.Tooltip("Share (%):Q", format=".1f")
        ]
    ).properties(height=350)

    st.altair_chart(
        pie_chart,
        use_container_width=True
    )

    st.caption(
        "Shares are calculated using distinct Consol bookings. "
        "This chart describes the recorded origin of shipments, "
        "not the nationality of suppliers."
    )

    # NI / SI HISTORICAL SHIPMENT DISTRIBUTION

    st.markdown("**North Island vs South Island Shipment Distribution**")

    # Map destination ports to islands
    port_to_island = {
        "AUCKLAND": "North Island",
        "TAURANGA": "North Island",
        "LYTTELTON": "South Island"
    }

    island_data = bookings[["Consol", "Destination"]].copy()

    island_data["Island"] = (
        island_data["Destination"]
        .astype(str)
        .str.strip()
        .str.upper()
        .map(port_to_island)
        .fillna("Other / Unmapped")
    )

    # Count unique historical bookings per island
    island_counts = (
        island_data.groupby("Island")["Consol"]
        .nunique()
        .reset_index(name="Bookings")
    )

    total_bookings = island_counts["Bookings"].sum()

    island_counts["Percentage"] = (
        island_counts["Bookings"] / total_bookings * 100
    )

    # Display KPIs
    ni_count = island_counts.loc[
        island_counts["Island"] == "North Island", "Bookings"
    ].sum()

    si_count = island_counts.loc[
        island_counts["Island"] == "South Island", "Bookings"
    ].sum()

    col1, col2 = st.columns(2)

    col1.metric(
        "North Island Bookings",
        f"{ni_count:,}",
        help=f"{ni_count / total_bookings * 100:.1f}% of bookings"
    )

    col2.metric(
        "South Island Bookings",
        f"{si_count:,}",
        help=f"{si_count / total_bookings * 100:.1f}% of bookings"
    )

    # Interactive donut chart
    island_chart = alt.Chart(island_counts).mark_arc(
        innerRadius=65
    ).encode(
        theta=alt.Theta("Bookings:Q"),
        color=alt.Color(
            "Island:N",
            title="Destination Island"
        ),
        tooltip=[
            alt.Tooltip("Island:N", title="Island"),
            alt.Tooltip("Bookings:Q", title="Bookings"),
            alt.Tooltip(
                "Percentage:Q",
                title="Share (%)",
                format=".1f"
            )
        ]
    ).properties(height=330)

    st.altair_chart(
        island_chart,
        use_container_width=True
    )

    st.caption(
        "Distribution based on distinct Consol bookings "
        "classified by destination port. "
        "This represents port of arrival, not final DC allocation."
    )

    st.markdown("**Historical transit-time analysis by shipping lane**")
    st.caption(
        "ETD-to-ETA is the recorded scheduled transit interval, not verified actual "
        "transit performance. This section considers SEA bookings with consistent "
        "origin, destination and departure records."
    )

    # One record per Consol booking is already available in `bookings`.
    lane_base = bookings.loc[
        bookings["Transport"].eq("SEA")
        & bookings["Mode"].isin(["FCL", "LCL"])
        & bookings["Route Consistent"]
        & bookings["Departure Consistent"]
    ].copy()

    lane_base["Transit Days"] = pd.to_numeric(
        lane_base["Transit Days"], errors="coerce"
    )
    lane_base["Valid Transit Days"] = lane_base["Transit Days"].where(
        lane_base["Transit Days"].between(0, 120, inclusive="both")
    )

    if lane_base.empty:
        st.info("No SEA bookings with consistent routes and dates are available.")
    else:
        origin_options = ["All origins"] + sorted(
            lane_base["Origin"].dropna().unique().tolist()
        )
        f_origin, f_destination = st.columns(2)

        with f_origin:
            transit_origin = st.selectbox(
                "Origin port",
                origin_options,
                key="transit_lane_origin"
            )

        origin_subset = lane_base
        if transit_origin != "All origins":
            origin_subset = origin_subset.loc[
                origin_subset["Origin"].eq(transit_origin)
            ]

        destination_options = ["All destinations"] + sorted(
            origin_subset["Destination"].dropna().unique().tolist()
        )

        with f_destination:
            transit_destination = st.selectbox(
                "Destination port",
                destination_options,
                key="transit_lane_destination"
            )

        selected_lane = origin_subset
        if transit_destination != "All destinations":
            selected_lane = selected_lane.loc[
                selected_lane["Destination"].eq(transit_destination)
            ]

        valid = selected_lane["Valid Transit Days"].dropna()

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Booking count", f"{selected_lane['Consol'].nunique():,}")
        k2.metric("Valid transit records", f"{len(valid):,}")
        k3.metric(
            "Median ETD→ETA",
            "—" if valid.empty else f"{valid.median():.0f} days"
        )
        k4.metric(
            "Average ETD→ETA",
            "—" if valid.empty else f"{valid.mean():.1f} days"
        )

        invalid_count = len(selected_lane) - len(valid)
        st.caption(
            f"{invalid_count:,} selected booking(s) have missing or out-of-range "
            "transit intervals and are excluded from the median and mean "
            "(valid: 0–120 days)."
        )

        if 0 < len(valid) < 5:
            st.warning(
                "Fewer than five valid transit records: "
                "treat this lane estimate as limited evidence."
            )
        elif valid.empty:
            st.warning("No valid transit times for the selected lane.")

        st.markdown(
            "**Shipping-lane comparison (all eligible historical SEA bookings)**"
        )

        lane_summary = (
            lane_base.groupby(["Origin", "Destination"], dropna=False)
            .agg(
                **{
                    "Bookings": ("Consol", "nunique"),
                    "Valid records": ("Valid Transit Days", "count"),
                    "Median ETD–ETA (days)": ("Valid Transit Days", "median"),
                    "Average ETD–ETA (days)": ("Valid Transit Days", "mean"),
                }
            )
            .reset_index()
            .sort_values(
                ["Bookings", "Origin", "Destination"],
                ascending=[False, True, True]
            )
        )

        lane_summary["Excluded records"] = (
            lane_summary["Bookings"] - lane_summary["Valid records"]
        )
        lane_summary["Evidence"] = lane_summary["Valid records"].apply(
            lambda n: "Limited (<5 valid)" if n < 5 else "5+ valid records"
        )

        st.dataframe(
            lane_summary.round(1),
            use_container_width=True,
            hide_index=True,
            height=350
        )

        st.caption(
            "The table uses the full eligible historical SEA population, "
            "independent of the two lane selectors above. Values are indicative "
            "scheduling assumptions, not guaranteed lead times or proof of cargo readiness."
        )

    st.markdown("**Bookings — traceable historical baseline**")
    destination_options = ["All"] + sorted(bookings["Destination"].dropna().unique().tolist())
    c1, c2 = st.columns(2)
    with c1:
        overview_destination = st.selectbox("Destination", destination_options, key="overview_dest")
    with c2:
        overview_mode = st.selectbox("Mode", ["All", "FCL", "LCL", "AIR"], key="overview_mode")
    view = bookings.copy()
    if overview_destination != "All":
        view = view[view["Destination"] == overview_destination]
    if overview_mode != "All":
        view = view[view["Mode"] == overview_mode]
    display = ["Consol", "Shipment Records", "ETD", "ETA", "Origin",
               "Destination", "Transport", "Mode", "Physical Containers",
               "Reported Containers", "Matched PO Count", "Supplier Count"]
    st.dataframe(view[display], use_container_width=True, hide_index=True, height=340)

with quality:
    st.subheader("Automatic validation and exception reporting")
    st.write(
        "The application splits comma-separated PO and container lists internally, "
        "preserves original source records, reconciles equipment counts and flags "
        "ambiguous relationships. **No source PO lines are automatically deleted.**"
    )
    st.dataframe(qa, use_container_width=True, hide_index=True)
    qa_checks = dict(zip(qa["Check"], qa["Count"]))
    if (qa_checks.get("Bookings with container count mismatches", 0) == 0
            and qa_checks.get("Bookings with equipment-type mismatches", 0) == 0):
        st.success("All booking-level listed container assignments reconcile with reported equipment counts.")
    else:
        st.warning("Some bookings have container-count discrepancies. Review before interpreting container totals.")

    with st.expander("Unmatched PO references"):
        st.dataframe(result["unmatched_po"], use_container_width=True, hide_index=True)
    with st.expander("Shipment records without a PO reference"):
        st.dataframe(result["missing_po"], use_container_width=True, hide_index=True)
    with st.expander("Container format exceptions"):
        if result["container_parse_issues"].empty:
            st.write("No unparsed container strings found.")
        else:
            st.dataframe(result["container_parse_issues"], use_container_width=True, hide_index=True)
    with st.expander("Booking inconsistencies (route, ETD or equipment)"):
        if result["bad_bookings"].empty:
            st.write("No booking-level route, ETD or equipment-count inconsistencies found.")
        else:
            st.dataframe(result["bad_bookings"], use_container_width=True, hide_index=True)
    with st.expander("Transit-date exceptions"):
        st.dataframe(result["bad_dates"], use_container_width=True, hide_index=True)

    st.warning(
        "Repeated-looking PO/SKU rows are **flagged only**, because the export "
        "does not contain a trustworthy PO line-item identifier. Automatically "
        "removing them could erase legitimate separate order lines."
    )
    st.caption(
        "For carton-based PO lines, the application checks ordered cartons × pieces "
        "per carton against total pieces; it does not use those figures as loaded CBM. "
        "A matched PO reference does not prove how ordered units were distributed "
        "across containers. Neither ordered quantity nor carton pack size is used "
        "as an actual shipment-loading measure."
    )

with suppliers_tab:
    st.subheader("Supplier segmentation — historical booking frequency")
    st.caption(
        "Supplier frequency is measured in distinct Consol booking references, "
        "not CBM, container utilisation or freight spend. Only bookings with "
        "one identifiable supplier are attributed to a supplier; multi-supplier "
        "and unlinked bookings are counted separately."
    )

    # 1. PERIOD FILTER — controls all results on this tab.
    date_col, month_col = st.columns(2)
    with date_col:
        supplier_date_basis = st.radio(
            "Date basis",
            ["ETD", "Freight Month"],
            horizontal=True,
            key="supplier_date_basis",
            help="ETD is the recorded estimated departure date; Freight Month "
                 "is the export's reporting month.",
        )

    source_dates = pd.to_datetime(bookings[supplier_date_basis], errors="coerce")
    month_values = source_dates.dt.to_period("M")
    available_months = sorted(
        month_values.dropna().astype(str).unique().tolist()
    )

    with month_col:
        selected_month = st.selectbox(
            "Shipping month",
            ["All months"] + available_months,
            key=f"supplier_month_{supplier_date_basis.replace(' ', '_').lower()}",
        )

    if selected_month == "All months":
        period_bookings = bookings.copy()
    else:
        period_bookings = bookings.loc[
            month_values.eq(pd.Period(selected_month))
        ].copy()

    st.caption(
        f"Viewing {selected_month.lower() if selected_month == 'All months' else selected_month} "
        f"using {supplier_date_basis}. All charts and tables below follow this selection. "
        "For a selected month, bookings with missing dates are excluded."
    )

    # 2. KPIs and single-supplier population.
    period_single = period_bookings.loc[
        period_bookings["Supplier Count"].eq(1)
        & period_bookings["Single Supplier"].ne("")
    ].copy()

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Suppliers in PO data (all)",
              f"{po['Supplier ID'].replace('', pd.NA).nunique():,}")
    k2.metric("Active single-booking suppliers",
              f"{period_single['Single Supplier'].nunique():,}")
    k3.metric("Single-supplier bookings", f"{len(period_single):,}")
    k4.metric("Multi-supplier / unknown",
              f"{int(period_bookings['Supplier Count'].ne(1).sum()):,}")

    if period_bookings.empty:
        st.info("No booking references fall in the selected month.")
    else:
        # 3. Recalculate Pareto within the selected period.
        supplier_frequency = (
            period_single.groupby("Single Supplier")
            .agg(**{
                "Bookings": ("Consol", "nunique"),
                "Associated Containers": ("Physical Containers", "sum"),
                "Matched PO References": ("Matched PO Count", "sum"),
            })
            .reset_index()
            .rename(columns={"Single Supplier": "Supplier ID"})
            .sort_values(["Bookings", "Supplier ID"], ascending=[False, True])
            .reset_index(drop=True)
        )

        if supplier_frequency.empty:
            st.info("There are no single-supplier bookings in this period.")
        else:
            total_single = supplier_frequency["Bookings"].sum()
            supplier_frequency["Share (%)"] = (
                supplier_frequency["Bookings"] / total_single * 100
            )
            supplier_frequency["Cumulative Share (%)"] = (
                supplier_frequency["Share (%)"].cumsum()
            )
            supplier_frequency.insert(
                0, "Rank", range(1, len(supplier_frequency) + 1)
            )

            top_limit = min(30, len(supplier_frequency))
            top_n = st.slider(
                "Suppliers displayed in chart", 1, top_limit,
                min(15, top_limit), key="supplier_chart_top_n",
            )

            chart_data = supplier_frequency.head(top_n)[
                ["Supplier ID", "Bookings"]
            ].copy()
            chart_data["Supplier ID"] = chart_data["Supplier ID"].astype(str)

            chart = alt.Chart(chart_data).mark_bar().encode(
                x=alt.X(
                    "Supplier ID:N",
                    sort=alt.SortField(field="Bookings", order="descending"),
                    axis=alt.Axis(title="Supplier ID", labelAngle=-65),
                ),
                y=alt.Y("Bookings:Q", title="Historical bookings"),
                tooltip=["Supplier ID:N", "Bookings:Q"],
            ).properties(height=310)

            st.altair_chart(chart, use_container_width=True)

            reached_80 = supplier_frequency["Cumulative Share (%)"].ge(80)
            n_80 = int(reached_80.idxmax() + 1)
            st.caption(
                f"{n_80} of {len(supplier_frequency):,} active supplier(s) "
                "account for at least 80% of bookings in the selected "
                "single-supplier subset. This is booking-frequency Pareto, "
                "not a cost, CBM or SKU ABC analysis."
            )

            st.dataframe(
                supplier_frequency.round(2),
                use_container_width=True,
                hide_index=True,
                height=320,
            )

        # 4. NEW: supplier-by-lane frequency table.
        st.markdown("**Supplier-by-shipping-lane booking frequency**")
        st.caption(
            "One row per supplier and origin–destination lane. Each Consol is "
            "counted only once within a supplier/lane. Bookings with mixed or "
            "unresolved ports are excluded. The table cannot establish "
            "available capacity or consolidation feasibility."
        )

        valid_routes = period_single.loc[
            period_single["Route Consistent"]
            & period_single["Origin"].notna()
            & period_single["Destination"].notna()
            & period_single["Origin"].ne("")
            & period_single["Destination"].ne("")
            & period_single["Origin"].ne("(MIXED)")
            & period_single["Destination"].ne("(MIXED)")
        ].copy()

        lane_frequency = (
            valid_routes.groupby(
                ["Single Supplier", "Origin", "Destination"],
                dropna=False,
            )["Consol"]
            .nunique()
            .reset_index(name="Booking count")
            .rename(columns={"Single Supplier": "Supplier ID"})
            .sort_values(
                ["Booking count", "Origin", "Destination", "Supplier ID"],
                ascending=[False, True, True, True],
            )
            .reset_index(drop=True)
        )

        if lane_frequency.empty:
            st.info("No supplier/lane records are available for this period.")
        else:
            lane_supplier = st.selectbox(
                "Filter lane table by supplier",
                ["All suppliers"]
                + sorted(lane_frequency["Supplier ID"].astype(str).unique().tolist()),
                key="supplier_lane_filter",
            )

            lane_display = lane_frequency

            if lane_supplier != "All suppliers":
                lane_display = lane_display.loc[
                    lane_display["Supplier ID"].astype(str).eq(lane_supplier)
                ]

            st.dataframe(
                lane_display,
                use_container_width=True,
                hide_index=True,
                height=360,
            )

            st.download_button(
                "Download supplier-by-lane table (CSV)",
                data=lane_display.to_csv(index=False).encode("utf-8-sig"),
                file_name="supplier_lane_frequency.csv",
                mime="text/csv",
                key="supplier_lane_download",
            )

        # 5. Purchasing-group view follows the same date filter.
        st.markdown("**Purchasing-group relationships**")

        matched_links = result["booking_po"].loc[
            result["booking_po"]["PO Found"],
            ["Consol", "PO Number"]
        ].drop_duplicates()

        po_groups = po[
            ["Purchasing Document", "Purchasing Group"]
        ].drop_duplicates()

        group_bookings = (
            matched_links.merge(
                period_bookings[["Consol"]].drop_duplicates(),
                on="Consol",
                how="inner"
            )
            .merge(
                po_groups,
                left_on="PO Number",
                right_on="Purchasing Document",
                how="inner"
            )
            [["Consol", "Purchasing Group"]]
            .drop_duplicates()
        )

        counts = (
            group_bookings.groupby("Purchasing Group")["Consol"]
            .nunique()
            .sort_values(ascending=False)
            .rename("Associated Bookings")
        )

        if counts.empty:
            st.info("No purchasing-group records for the selected period.")
        else:
            st.bar_chart(counts, height=260)

        st.caption(
            "A booking linked to more than one purchasing group is counted "
            "once per group; do not sum purchasing-group counts as unique bookings."
        )

with sku_tab:
    st.subheader("SKU & NI/SI Allocation")

    st.caption(
        "Analysis of PO ordered pieces by the destination port "
        "of associated historical bookings. Not actual shipped "
        "quantities or DC inventory."
    )

    # 1. Classify destination ports

    port_island = {
        "AUCKLAND": "North Island",
        "TAURANGA": "North Island",
        "LYTTELTON": "South Island",
    }

    booking_locations = bookings[
        ["Consol", "Destination", "Freight Month"]
    ].copy()

    booking_locations["Island"] = (
        booking_locations["Destination"].map(port_island)
    )

    available_months = sorted(
        booking_locations["Freight Month"]
        .dropna()
        .dt.to_period("M")
        .astype(str)
        .unique()
        .tolist()
    )

    if not available_months:
        st.warning("No valid freight-month dates available.")

    else:
        # 2. Interactive filters

        period_start, period_end = st.select_slider(
            "Freight month range",
            options=available_months,
            value=(available_months[0], available_months[-1]),
            key="sku_alloc_month_range",
        )

        supplier_options = sorted(
            x for x in po["Supplier ID"].unique() if x
        )

        chosen_supplier = st.selectbox(
            "Supplier ID (optional)",
            ["All suppliers"] + supplier_options,
            key="sku_alloc_supplier",
        )

        # 3. Filter historical bookings by period

        periods = (
            booking_locations["Freight Month"].dt.to_period("M")
        )

        period_bookings = booking_locations[
            periods.between(
                pd.Period(period_start),
                pd.Period(period_end)
            )
        ][["Consol", "Island"]]

        # 4. Link POs to bookings without multiplying PO lines

        po_links = result["booking_po"].loc[
            result["booking_po"]["PO Found"],
            ["Consol", "PO Number"],
        ].drop_duplicates()

        linked = po_links.merge(
            period_bookings,
            on="Consol",
            how="inner",
        )

        # Exclude POs split across multiple bookings:
        # their full ordered quantity cannot safely be
        # allocated to a particular shipment/date.

        booking_counts = (
            po_links.groupby("PO Number")["Consol"].nunique()
        )

        split_pos = set(
            booking_counts[booking_counts > 1].index
        )

        split_count = len(
            set(linked["PO Number"]) & split_pos
        )

        linked = linked[
            ~linked["PO Number"].isin(split_pos)
        ]

        # A PO must have one unambiguous island

        def one_island(values):
            distinct = set(values.dropna())

            if len(distinct) == 1 and values.notna().all():
                return next(iter(distinct))

            return "Unresolved"

        po_island = (
            linked.groupby("PO Number")["Island"]
            .agg(one_island)
            .rename("Island")
            .rename_axis("Purchasing Document")
            .reset_index()
        )

        # 5. Attach island to PO/SKU records

        attributed = po.merge(
            po_island,
            on="Purchasing Document",
            how="inner",
            validate="many_to_one",
        )

        unresolved_count = attributed.loc[
            attributed["Island"].eq("Unresolved"),
            "Purchasing Document",
        ].nunique()

        attributed = attributed[
            attributed["Island"].isin([
                "North Island",
                "South Island",
            ])
            & attributed["Total Pcs Parsed"].gt(0)
            & attributed["SKU ID"].ne("")
        ].copy()

        if chosen_supplier != "All suppliers":
            attributed = attributed[
                attributed["Supplier ID"] == chosen_supplier
            ]

        if attributed.empty:
            st.info(
                "No valid PO/SKU quantities match this selection."
            )

        else:
            # 6. Aggregate ordered pieces by SKU and island

            sku_data = (
                attributed.groupby(["SKU ID", "Island"])[
                    "Total Pcs Parsed"
                ]
                .sum()
                .unstack(fill_value=0)
                .reindex(
                    columns=["North Island", "South Island"],
                    fill_value=0,
                )
            )

            sku_data["Total Pieces"] = (
                sku_data["North Island"]
                + sku_data["South Island"]
            )

            sku_data = sku_data[
                sku_data["Total Pieces"] > 0
            ]

            sku_data["NI %"] = (
                sku_data["North Island"]
                / sku_data["Total Pieces"] * 100
            )

            sku_data["SI %"] = 100 - sku_data["NI %"]

            # 7. Calculate two overall allocation measures

            # Equal weighting: every SKU counts equally
            average_ni = sku_data["NI %"].mean()

            # Piece weighting: larger quantities count more
            weighted_ni = (
                sku_data["North Island"].sum()
                / sku_data["Total Pieces"].sum()
                * 100
            )

            # 8. Display two allocation charts

            st.markdown("### Overall NI/SI Allocation")

            def allocation_donut(ni_share):
                chart_data = pd.DataFrame({
                    "Island": [
                        "North Island",
                        "South Island",
                    ],
                    "Share (%)": [
                        ni_share,
                        100 - ni_share,
                    ],
                })

                return alt.Chart(
                    chart_data
                ).mark_arc(
                    innerRadius=60
                ).encode(
                    theta=alt.Theta("Share (%):Q"),
                    color=alt.Color(
                        "Island:N",
                        title="Destination island",
                    ),
                    tooltip=[
                        "Island:N",
                        alt.Tooltip(
                            "Share (%):Q",
                            format=".1f",
                        ),
                    ],
                ).properties(height=270)

            left, right = st.columns(2)

            with left:
                st.markdown(
                    "**Average Allocation Across SKUs**"
                )

                st.altair_chart(
                    allocation_donut(average_ni),
                    use_container_width=True,
                )

                st.caption(
                    f"NI: {average_ni:.1f}% | "
                    f"SI: {100-average_ni:.1f}%. "
                    "Each SKU has equal weight."
                )

            with right:
                st.markdown(
                    "**Total Ordered-Piece Allocation**"
                )

                st.altair_chart(
                    allocation_donut(weighted_ni),
                    use_container_width=True,
                )

                st.caption(
                    f"NI: {weighted_ni:.1f}% | "
                    f"SI: {100-weighted_ni:.1f}%. "
                    "Weighted by ordered pieces."
                )

            # 9. Display coverage information

            st.caption(
                f"{len(sku_data):,} SKUs and "
                f"{attributed['Purchasing Document'].nunique():,} "
                "matched POs contribute to this selection. "
                f"{unresolved_count:,} unresolved-island POs "
                f"and {split_count:,} split POs are excluded."
            )

            # 10. Searchable SKU selection

            st.markdown("### Individual SKU Allocation")

            chosen_sku = st.selectbox(
                "Search by SKU ID",
                ["All SKUs"]
                + sorted(sku_data.index.tolist()),
                key="sku_alloc_sku",
            )

            detail = sku_data.copy()

            if chosen_sku != "All SKUs":
                detail = detail.loc[[chosen_sku]]

                row = detail.iloc[0]

                k1, k2, k3 = st.columns(3)

                k1.metric(
                    "NI Ordered Pieces",
                    f"{row['North Island']:,.0f}",
                )

                k2.metric(
                    "SI Ordered Pieces",
                    f"{row['South Island']:,.0f}",
                )

                k3.metric(
                    "NI Allocation",
                    f"{row['NI %']:.1f}%",
                )

                st.altair_chart(
                    allocation_donut(row["NI %"]),
                    use_container_width=True,
                )

            # 11. Detailed SKU allocation table

            st.markdown("### SKU Allocation Details")

            display = detail.rename(columns={
                "North Island": "NI Ordered Pieces",
                "South Island": "SI Ordered Pieces",
                "Total Pieces": "Total Ordered Pieces",
            })

            display = (
                display.reset_index()
                .sort_values(
                    "Total Ordered Pieces",
                    ascending=False,
                )
            )

            st.dataframe(
                display.round(1),
                use_container_width=True,
                hide_index=True,
            )

            st.warning(
                "PO source lines are retained, including "
                "repeated-looking records that have not been "
                "verified as duplicates. Quantities represent "
                "ordered pieces associated with arrival ports, "
                "not confirmed shipments or final DC allocation."
            )

with screening:
    st.subheader("Historical route and departure-date compatibility")
    st.warning(
        "A matched candidate is **not a feasible container reduction**. "
        "Actual cargo volumes/weights, readiness, vessel cut-offs, loading "
        "constraints, charges and service impacts are unknown. "
        "Candidates may share the same booking and cannot be summed as savings."
    )

    origins = ["All"] + sorted(
        [p for p in bookings["Origin"].dropna().unique() if p and p != "(MIXED)"]
    )
    destinations = ["All"] + sorted(
        [p for p in bookings["Destination"].dropna().unique() if p and p != "(MIXED)"]
    )
    c1, c2, c3 = st.columns(3)
    with c1:
        screen_origin = st.selectbox("Origin port", origins, key="screen_origin")
    with c2:
        screen_destination = st.selectbox("Destination port", destinations, key="screen_destination")
    with c3:
        window_days = st.selectbox("Maximum ETD gap", [7, 14, 21], index=1)

    # ETD PERIOD SLICER -----------------------------------------------------
    # Dates here are historical estimated departures, not cargo-ready dates.
    # Filtering BEFORE pair/group generation ensures both bookings are in range.
    st.markdown("**ETD period filter**")
    all_etds = pd.to_datetime(bookings["ETD"], errors="coerce")
    valid_etds = all_etds.dropna()

    if valid_etds.empty:
        st.warning("No valid ETD dates are available in the uploaded workbook.")
        screen_bookings = bookings.iloc[0:0].copy()
        screen_start = screen_end = None
    else:
        available_months = sorted(
            valid_etds.dt.to_period("M").astype(str).unique().tolist()
        )
        selected_month = st.selectbox(
            "Quick-select ETD month",
            ["All dates"] + available_months,
            index=0,
            format_func=lambda v: (
                "All dates" if v == "All dates"
                else pd.Period(v, freq="M").strftime("%B %Y")
            ),
            key="screen_etd_month",
            help="Select a month, or leave All dates to inspect the full export.",
        )

        first_date = valid_etds.min().date()
        last_date = valid_etds.max().date()
        if selected_month == "All dates":
            slider_min, slider_max = first_date, last_date
        else:
            period = pd.Period(selected_month, freq="M")
            slider_min = max(first_date, period.start_time.date())
            slider_max = min(last_date, period.end_time.date())

        # Different keys per month avoid stale values outside new slider bounds.
        if slider_min < slider_max:
            screen_start, screen_end = st.slider(
                "ETD date range (inclusive)",
                min_value=slider_min,
                max_value=slider_max,
                value=(slider_min, slider_max),
                format="DD MMM YYYY",
                key=f"screen_etd_date_range_{selected_month}",
                help="Both ETDs must fall inside this range; the ETD-gap filter remains separate.",
            )
        else:
            screen_start = screen_end = slider_min
            st.caption(f"Only one calendar date is available: {screen_start:%d %b %Y}.")

        in_date_range = (
            all_etds.ge(pd.Timestamp(screen_start))
            & all_etds.lt(pd.Timestamp(screen_end) + pd.Timedelta(days=1))
        )
        screen_bookings = bookings.loc[in_date_range.fillna(False)].copy()
        st.caption(
            f"Selected ETD period: {screen_start:%d %b %Y} – "
            f"{screen_end:%d %b %Y} (inclusive). "
            f"{len(screen_bookings):,} booking(s) have ETDs in this period. "
            "Both bookings in any candidate must fall within this range. "
            "The 7/14/21-day setting controls the maximum gap between bookings."
        )
    # END ETD PERIOD SLICER -------------------------------------------------

    if screen_bookings.empty:
        pairs, truncated, n_eligible = pd.DataFrame(), False, 0
    else:
        with st.spinner("Comparing selected historical bookings by lane and ETD…"):
            pairs, truncated, n_eligible = screen_pairs(
                screen_bookings, window_days=window_days,
                origin=screen_origin, destination=screen_destination,
            )
    
    # Count unique bookings across both sides of the pair matrix.
    def distinct_bookings(pair_frame):
        if pair_frame.empty:
            return 0
        return len(
            set(pair_frame["Consol A"].dropna())
            | set(pair_frame["Consol B"].dropna())
        )

    # 1. MODE AND SUPPLIER FILTERS
    selected_type = "All"
    selected_relation = "All"

    if not pairs.empty:
        f1, f2 = st.columns(2)

        with f1:
            selected_type = st.selectbox(
                "Mode composition",
                ["All"] + sorted(
                    pairs["Mode Combination"].dropna().unique().tolist()
                ),
                key="screen_mode_composition",
            )

        with f2:
            selected_relation = st.selectbox(
                "Supplier relationship",
                ["All"] + sorted(
                    pairs["Supplier Relationship"].dropna().unique().tolist()
                ),
                key="screen_supplier_relationship",
            )

    # Apply both filters to the main screening results.
    show = pairs.copy()

    if not show.empty:
        if selected_type != "All":
            show = show.loc[
                show["Mode Combination"].eq(selected_type)
            ]

        if selected_relation != "All":
            show = show.loc[
                show["Supplier Relationship"].eq(selected_relation)
            ]

    # Separate cross-supplier population for diagnostic analysis.
    # It follows the date, route, window and mode filters,
    # independently of the supplier relationship dropdown.
    cross_pairs = pairs.copy()

    if not cross_pairs.empty:
        if selected_type != "All":
            cross_pairs = cross_pairs.loc[
                cross_pairs["Mode Combination"].eq(selected_type)
            ]

        cross_pairs = cross_pairs.loc[
            cross_pairs["Supplier Relationship"].eq(
                "Different suppliers"
            )
        ]

    # 2. UPDATED SCREENING KPIs
    st.markdown("### Compatibility screening summary")

    a, b, c, d, e = st.columns(5)

    a.metric(
        "Bookings in ETD period",
        f"{len(screen_bookings):,}"
    )

    b.metric(
        "Eligible SEA bookings",
        f"{n_eligible:,}"
    )

    c.metric(
        "Matching pairs (filtered)",
        f"{len(show):,}"
    )

    d.metric(
        "Distinct bookings (filtered)",
        f"{distinct_bookings(show):,}"
    )

    e.metric(
        "Distinct bookings in different-supplier pairs",
        f"{distinct_bookings(cross_pairs):,}"
    )

    st.caption(
        "Matching pairs and distinct bookings (filtered) follow both "
        "Mode composition and Supplier relationship. "
        "The final KPI independently reports different-supplier matches "
        "under the selected date, route, ETD-gap and mode settings. "
        "Eligible SEA bookings is counted before pair-level filters."
    )

    if truncated:
        st.error(
            "Pair generation reached its safety cap. "
            "Results for this window are incomplete. "
            "Narrow the route filters."
        )

    # 3. EXISTING COMPATIBILITY SCREENING MATRIX
    st.markdown("**Compatibility screening matrix (pairs)**")

    st.write(
        f"{len(show):,} matching pair(s) after filters"
    )

    if show.empty:
        st.info(
            "No booking pairs meet the selected filters."
        )

    else:
        st.dataframe(
            show,
            use_container_width=True,
            hide_index=True,
            height=420
        )

        st.caption(
            "Bookings may appear in multiple candidate pairs. "
            "Overlap indicators in the matrix are based on the "
            "original route/date-screened pair population. "
            "These candidates are not verified container reductions "
            "or independent cost-saving opportunities."
        )

    # 4. COMPARISON OF 7-, 14- AND 21-DAY WINDOWS
    st.markdown(
        "### Cross-supplier compatibility across ETD windows"
    )

    st.caption(
        "This table compares all three ETD-gap assumptions using "
        "the currently selected ETD period, origin, destination "
        "and mode. Different-supplier statistics are shown "
        "regardless of the supplier relationship dropdown."
    )

    if screen_bookings.empty:
        st.info(
            "No bookings are available for the selected period."
        )

    else:
        # Generate the maximum 21-day candidate population once.
        # Smaller windows are subsets of this population.
        if window_days == 21:
            comparison_pairs = pairs
            comparison_truncated = truncated

        else:
            with st.spinner(
                "Comparing 7-, 14- and 21-day windows..."
            ):
                comparison_pairs, comparison_truncated, _ = (
                    screen_pairs(
                        screen_bookings,
                        window_days=21,
                        origin=screen_origin,
                        destination=screen_destination,
                    )
                )

        if comparison_truncated:
            st.warning(
                "The 21-day comparison reached the safety cap. "
                "The full comparison cannot be calculated reliably. "
                "Please narrow the origin/destination filters."
            )

        elif comparison_pairs.empty:
            st.info(
                "No compatible booking pairs found "
                "for the comparison."
            )

        else:
            etd_differences = pd.to_numeric(
                comparison_pairs["ETD Gap (Days)"],
                errors="coerce"
            )

            comparison_rows = []

            for gap in [7, 14, 21]:

                window_set = comparison_pairs.loc[
                    etd_differences.le(gap)
                ]

                # Apply mode filter.
                if selected_type != "All":
                    window_set = window_set.loc[
                        window_set["Mode Combination"].eq(
                            selected_type
                        )
                    ]

                # Pair counts for the currently selected relationship.
                selected_set = window_set

                if selected_relation != "All":
                    selected_set = window_set.loc[
                        window_set["Supplier Relationship"].eq(
                            selected_relation
                        )
                    ]

                # Independent different-supplier comparison.
                cross_set = window_set.loc[
                    window_set["Supplier Relationship"].eq(
                        "Different suppliers"
                    )
                ]

                cross_unique = distinct_bookings(cross_set)

                coverage = (
                    cross_unique / n_eligible * 100
                    if n_eligible > 0
                    else 0
                )

                comparison_rows.append({
                    "Max ETD gap (days)": gap,
                    "Pairs (selected relationship)": len(
                        selected_set
                    ),
                    "Distinct bookings (selected relationship)":
                        distinct_bookings(selected_set),
                    "Different-supplier pairs": len(cross_set),
                    "Distinct bookings in different-supplier pairs":
                        cross_unique,
                    "Cross-supplier booking coverage (%)":
                        round(coverage, 1),
                })

            comparison_df = pd.DataFrame(
                comparison_rows
            )

            st.dataframe(
                comparison_df,
                use_container_width=True,
                hide_index=True
            )

            st.caption(
                "Coverage (%) = distinct bookings involved in "
                "different-supplier pairs / eligible SEA bookings × 100. "
                "Each booking is counted once within a window, "
                "even if it appears in several pairs."
            )

    # 5. DIFFERENT-SUPPLIER SHIPPING-LANE BREAKDOWN
    st.markdown(
        "### Different-supplier compatibility by shipping lane"
    )

    st.caption(
        "This table uses the selected ETD period, ETD gap, "
        "origin/destination filters and mode. "
        "It always analyses different-supplier pairs."
    )

    if cross_pairs.empty:
        st.info(
            "No different-supplier pairs meet the selected conditions."
        )

    else:
        lane_rows = []

        for (origin, destination), group in cross_pairs.groupby(
            ["Origin", "Destination"],
            dropna=False
        ):

            lane_rows.append({
                "Origin": origin,
                "Destination": destination,
                "Different-supplier pairs": len(group),
                "Distinct bookings involved":
                    distinct_bookings(group),
            })

        lane_summary = pd.DataFrame(
            lane_rows
        )

        lane_summary = (
            lane_summary
            .sort_values(
                [
                    "Different-supplier pairs",
                    "Distinct bookings involved"
                ],
                ascending=[False, False]
            )
            .reset_index(drop=True)
        )

        st.dataframe(
            lane_summary,
            use_container_width=True,
            hide_index=True,
            height=320
        )

        st.download_button(
            "Download lane breakdown (CSV)",
            data=lane_summary.to_csv(
                index=False
            ).encode("utf-8-sig"),
            file_name="different_supplier_lane_screening.csv",
            mime="text/csv",
            key="screen_cross_supplier_lane_csv",
        )

        st.caption(
            "Distinct bookings are counted once within each lane. "
            "Matching pairs may overlap and must not be interpreted "
            "as achievable container reductions."
        )

    # 6. PRESERVE THE EXISTING CANDIDATE INSPECTION
    if not show.empty:

        st.markdown(
            "**Inspect a candidate and its underlying bookings**"
        )

        options = show.head(350)["Candidate ID"].tolist()

        if options:
            candidate_id = st.selectbox(
                "Candidate ID (first 350 filtered matches)",
                options
            )

            selected = show.loc[
                show["Candidate ID"].eq(candidate_id)
            ].iloc[0]

            detail = bookings.loc[
                bookings["Consol"].isin([
                    selected["Consol A"],
                    selected["Consol B"]
                ])
            ]

            cols = [
                "Consol",
                "ETD",
                "Origin",
                "Destination",
                "Mode",
                "Physical Containers",
                "Supplier IDs",
                "Matched PO Count"
            ]

            st.dataframe(
                detail[cols],
                use_container_width=True,
                hide_index=True
            )

            st.caption(
                "Supplier IDs come from linked POs. "
                "No PO or SKU has been assigned "
                "to an individual container."
            )

    with st.expander("Optional: screen groups of 3 or 4 historical bookings"):
        st.write(
            "This is a **bounded exploratory search**. It checks shared ports "
            "and departure-date spread only. Without cargo-loading data, "
            "it cannot verify that several bookings could fit in fewer containers."
        )
        if screen_bookings.empty:
            st.info("No bookings fall within the selected ETD period.")
        elif screen_origin == "All" or screen_destination == "All":
            st.info("Select one specific origin **and** destination above before running multi-booking screening.")
        else:
            multi_size = st.selectbox("Bookings per candidate group", [3, 4])
            run_multi = st.checkbox("Run bounded group search (up to 5,000 matches)")
            if run_multi:
                groups, group_truncated = screen_groups(
                    screen_bookings, window_days=window_days, group_size=multi_size,
                    origin=screen_origin, destination=screen_destination, cap=5000,
                )
                st.metric("Multi-booking review groups", f"{len(groups):,}")
                if group_truncated:
                    st.warning("The 5,000-group limit was reached; results are incomplete, not exhaustive.")
                if not groups.empty:
                    st.dataframe(groups.head(1000), use_container_width=True, hide_index=True)
                    st.caption("Showing up to 1,000 groups. These are overlapping timing candidates, not loading-feasible plans.")
                else:
                    st.info("No groups found with the selected filters.")

with methodology:
    st.subheader("Scope and evidence rules")
    st.markdown(
        """
**Artefact 1: retrospective historical screening, not forward shipment scheduling.**

1. **Unit of analysis:** `Consol` is treated as one historic booking. Its
   `Consol Shipment` subrecords and linked PO numbers are not separate
   physical containers. A listed container is counted once per `(Consol, Container ID)`.
2. **Supplier link:** Supplier ID is derived from the PO sheet through individual
   PO references. One booking may link to several suppliers. The same PO cannot
   be assigned to a physical container from these sheets alone.
3. **Historical matching:** Two distinct SEA bookings must have exactly matching
   origin and destination ports, both ETDs within the selected inclusive ETD period,
   and ETDs no more than the selected 7/14/21 days apart. AIR is described
   separately and is not screened with ocean cargo.
4. **Three-to-four-booking groups:** Generated on demand within one selected lane
   and a bounded result limit; results may be incomplete when capped.
5. **No unsupported loading model:** No CBM, cargo weight, usable capacity,
   container elimination, cost saving or OSA calculation is made.
6. **No double-counting claims:** A booking can appear in multiple candidate pairs;
   these alternatives cannot all be implemented simultaneously.
7. **Data-quality transparency:** Unmatched PO links, repeated-looking PO lines,
   reused container references and contradictory equipment counts are reported.
   Source records are not silently corrected or removed.

**Not included:** Logistics cost comparisons, SKU-to-container allocation,
actual loading feasibility, service-risk evaluation, future replenishment
scheduling or recommendations to change shipments.
"""
    )
    st.info(
        "This application is a prototype. Client ERP extracts can change. "
        "The upload is processed by the server that hosts Streamlit; obtain "
        "client approval before uploading confidential data to any public/cloud deployment."
    )
