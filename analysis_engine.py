"""Historical Briscoe shipment screening engine.

Two-sheet ERP export -> validated shipment, PO and physical-container tables.
NO CBM, loading, service or cost estimates are produced by this engine.
"""
from __future__ import annotations

from collections import Counter
from datetime import date, datetime
from io import BytesIO
from itertools import combinations
import hashlib
import re

import pandas as pd

SHIP_SHEET = "Shipping Info"
PO_SHEET = "SKU Data"
EQUIPMENT_COLUMNS = [
    "FCL Equip 20GP", "FCL Equip 20GPNOR", "FCL Equip 40GP",
    "FCL Equip 40GPNOR", "FCL Equip 40HC", "FCL Equip 40GPRF",
]
REQUIRED_SHIPMENT = [
    "Freight Month Year", "Consol", "Consol Shipment", "ETD", "ETA",
    "Orders Linked to Shipment", "Transport Mode", "Container Mode",
    "Origin Port Name Consolidated", "Destination Port Name",
    "Container Numbers & Container Types (FCL)", *EQUIPMENT_COLUMNS,
    "Total Order Count",
]
REQUIRED_PO = [
    "Purchasing Document", "Supplier ID", "SKU ID", "Purchasing Group",
    "Site", "Order Quantity", "Order Unit", "Total Pcs",
]
CONTAINER_PATTERN = re.compile(r"^\s*([^\[\],;]+?)\s*\[\s*([^\]]+)\s*\]\s*$")
EMPTY_MARKERS = {"", "-", "—", "N/A", "NA", "NONE", "NAN", "NULL"}


def clean_id(value):
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if float(value).is_integer():
            return str(int(value))
    text = str(value).strip()
    if text.upper() in EMPTY_MARKERS:
        return ""
    if re.fullmatch(r"\d+\.0+", text):
        return text.split(".")[0]
    return text


def clean_code(value):
    return clean_id(value).upper()


def parse_excel_date(value):
    if value is None or pd.isna(value):
        return pd.NaT
    if isinstance(value, (pd.Timestamp, datetime, date)):
        return pd.Timestamp(value).normalize()
    if isinstance(value, (float, int)):
        number = float(value)
        if 20000 <= number <= 90000:
            return (pd.Timestamp("1899-12-30") + pd.to_timedelta(number, unit="D")).normalize()
    value = str(value).strip()
    if not value or value.upper() in EMPTY_MARKERS:
        return pd.NaT
    if re.fullmatch(r"\d{4,5}(\.0+)?", value):
        serial = float(value)
        if 20000 <= serial <= 90000:
            return (pd.Timestamp("1899-12-30") + pd.to_timedelta(serial, unit="D")).normalize()
    parsed = pd.to_datetime(value, errors="coerce", dayfirst=True)
    return parsed.normalize() if pd.notna(parsed) else pd.NaT


def first_unique_or_mixed(values):
    distinct = sorted({clean_id(x) for x in values if clean_id(x)})
    if len(distinct) == 1:
        return distinct[0]
    return "(MIXED)" if len(distinct) > 1 else ""


def parse_reference_list(value):
    text = clean_id(value)
    if not text:
        return []
    return [x.strip() for x in re.split(r"[,;\n]+", text) if clean_id(x)]


def parse_container_list(value):
    text = clean_id(value)
    if not text:
        return [], []
    extracted, unparsed = [], []
    for piece in re.split(r"[,;\n]+", text):
        part = piece.strip()
        if not part:
            continue
        match = CONTAINER_PATTERN.match(part)
        if match:
            extracted.append((match.group(1).strip().upper(), match.group(2).strip().upper()))
        else:
            unparsed.append(part)
    return extracted, unparsed


def load_export(upload_bytes: bytes):
    try:
        sheets = pd.read_excel(
            BytesIO(upload_bytes),
            sheet_name=[SHIP_SHEET, PO_SHEET],
            engine="openpyxl",
            dtype=object,
        )
    except ValueError as exc:
        raise ValueError(
            "Expected worksheets named 'Shipping Info' and 'SKU Data'. "
            "Please upload the original two-sheet export."
        ) from exc
    shipping = sheets[SHIP_SHEET].copy()
    po = sheets[PO_SHEET].copy()
    shipping.columns = shipping.columns.map(lambda x: str(x).strip())
    po.columns = po.columns.map(lambda x: str(x).strip())
    miss_s = [c for c in REQUIRED_SHIPMENT if c not in shipping.columns]
    miss_p = [c for c in REQUIRED_PO if c not in po.columns]
    if miss_s or miss_p:
        raise ValueError(
            "Missing fields in ERP export. "
            + ("Shipping Info: " + ", ".join(miss_s) + ". " if miss_s else "")
            + ("SKU Data: " + ", ".join(miss_p) if miss_p else "")
        )
    return build_tables(shipping, po)


def build_tables(shipping_raw: pd.DataFrame, po_raw: pd.DataFrame):
    shipping = shipping_raw.copy()
    po = po_raw.copy()
    shipping["Excel Row"] = range(2, len(shipping) + 2)
    po["Excel Row"] = range(2, len(po) + 2)

    for col in ("Consol", "Consol Shipment"):
        shipping[col] = shipping[col].map(clean_id)
    shipping["Origin"] = shipping["Origin Port Name Consolidated"].map(clean_code)
    shipping["Destination"] = shipping["Destination Port Name"].map(clean_code)
    shipping["Mode"] = shipping["Container Mode"].map(clean_code)
    shipping["Transport"] = shipping["Transport Mode"].map(clean_code)
    shipping["ETD Parsed"] = shipping["ETD"].map(parse_excel_date)
    shipping["ETA Parsed"] = shipping["ETA"].map(parse_excel_date)
    shipping["Freight Month Parsed"] = shipping["Freight Month Year"].map(parse_excel_date)
    for col in EQUIPMENT_COLUMNS + ["Total Order Count"]:
        shipping[col + " Parsed"] = pd.to_numeric(shipping[col], errors="coerce")
    e_cols = [x + " Parsed" for x in EQUIPMENT_COLUMNS]
    shipping["Reported Equipment"] = shipping[e_cols].sum(axis=1, min_count=1)
    shipping["Reported Order/Equip Difference"] = (
        shipping["Total Order Count Parsed"] - shipping["Reported Equipment"]
    )
    shipping["Transit Days"] = (
        shipping["ETA Parsed"] - shipping["ETD Parsed"]
    ).dt.days

    for col in ("Purchasing Document", "Supplier ID", "SKU ID", "Purchasing Group", "Site"):
        po[col] = po[col].map(clean_id)
    po["Order Unit Clean"] = po["Order Unit"].map(clean_code)
    for col in ("Order Quantity", "Total Pcs"):
        po[col + " Parsed"] = pd.to_numeric(po[col], errors="coerce")
    if "No. of Pcs in 1 Ctn" in po.columns:
        po["Pcs per Carton Parsed"] = pd.to_numeric(
            po["No. of Pcs in 1 Ctn"], errors="coerce"
        )
    else:
        po["Pcs per Carton Parsed"] = float("nan")

    # Each source booking/subshipment-to-PO relationship is independent of container assignment.
    link_rows, missing_po_rows = [], []
    for rec in shipping[["Consol", "Consol Shipment", "Orders Linked to Shipment", "Excel Row"]].itertuples(index=False, name=None):
        booking, shipment_ref, raw_refs, excel_row = rec
        refs = parse_reference_list(raw_refs)
        if not refs:
            missing_po_rows.append({"Excel Row": excel_row, "Consol": booking,
                                    "Consol Shipment": shipment_ref,
                                    "Issue": "No PO reference"})
        for ref in refs:
            link_rows.append({"Consol": booking, "Consol Shipment": shipment_ref,
                              "PO Number": clean_id(ref), "Excel Row": excel_row})
    po_links_raw = pd.DataFrame(link_rows, columns=["Consol", "Consol Shipment", "PO Number", "Excel Row"])
    repeated_link_count = int(po_links_raw.duplicated(["Consol", "Consol Shipment", "PO Number"]).sum())
    po_links = po_links_raw.drop_duplicates(["Consol", "Consol Shipment", "PO Number"]).copy()
    known_po = set(po["Purchasing Document"])
    po_links["PO Found"] = po_links["PO Number"].isin(known_po)
    po_links["PO Format"] = po_links["PO Number"].str.fullmatch(r"\d+").fillna(False)
    po_links["Match Status"] = po_links["PO Found"].map({True: "Matched", False: "PO not found"})

    # Parse physical containers; a container may be referenced on several subshipments.
    container_rows, parse_issues = [], []
    cols = ["Consol", "Consol Shipment", "Container Numbers & Container Types (FCL)", "Excel Row"]
    for booking, shipment_ref, raw_containers, row_num in shipping[cols].itertuples(index=False, name=None):
        extracted, unparsed = parse_container_list(raw_containers)
        for number, equipment in extracted:
            container_rows.append({"Consol": booking, "Consol Shipment": shipment_ref,
                                   "Container ID": number, "Container Type": equipment,
                                   "Excel Row": row_num})
        for bad in unparsed:
            parse_issues.append({"Excel Row": row_num, "Consol": booking,
                                 "Consol Shipment": shipment_ref,
                                 "Issue": "Unparsed container reference", "Value": bad})
    container_links = pd.DataFrame(container_rows, columns=["Consol", "Consol Shipment", "Container ID", "Container Type", "Excel Row"])
    if container_links.empty:
        booking_containers = container_links.copy()
        repeated_container_links = 0
    else:
        repeated_container_links = int(container_links.duplicated(["Consol", "Container ID"]).sum())
        booking_containers = container_links.drop_duplicates(["Consol", "Container ID"]).copy()

    # Group at the booking level, not at SKU-line or subshipment level.
    shipping_valid = shipping[shipping["Consol"] != ""].copy()
    grouped = shipping_valid.groupby("Consol", sort=False)
    bookings = grouped.agg(
        **{
            "Shipment Records": ("Consol Shipment", "nunique"),
            "Source Rows": ("Excel Row", "size"),
            "Origin": ("Origin", first_unique_or_mixed),
            "Destination": ("Destination", first_unique_or_mixed),
            "Transport": ("Transport", first_unique_or_mixed),
            "Mode": ("Mode", first_unique_or_mixed),
            "ETD": ("ETD Parsed", "min"),
            "ETA": ("ETA Parsed", "max"),
            "Freight Month": ("Freight Month Parsed", "min"),
            "ETD Values": ("ETD Parsed", "nunique"),
            "ETA Values": ("ETA Parsed", "nunique"),
            "Reported Containers": ("Reported Equipment", "sum"),
            "Reported Count Field": ("Total Order Count Parsed", "sum"),
        }
    ).reset_index()
    bookings["Physical Containers"] = bookings["Consol"].map(
        booking_containers.groupby("Consol")["Container ID"].nunique()
        if not booking_containers.empty else {}
    ).fillna(0).astype(int)
    bookings["Reported Containers"] = bookings["Reported Containers"].astype(int)
    bookings["Equipment Reconciles"] = (
        bookings["Physical Containers"] == bookings["Reported Containers"]
    )
    # Separate equipment-type reconciliation prevents cancelling errors.
    reported_by_type = shipping_valid.groupby("Consol")[[
        c + " Parsed" for c in EQUIPMENT_COLUMNS
    ]].sum()
    if booking_containers.empty:
        actual_by_type = pd.DataFrame(index=reported_by_type.index)
    else:
        actual_by_type = booking_containers.groupby(
            ["Consol", "Container Type"]
        )["Container ID"].count().unstack(fill_value=0)
    type_match = pd.Series(True, index=reported_by_type.index)
    for equip in EQUIPMENT_COLUMNS:
        etype = equip.replace("FCL Equip ", "")
        expected = reported_by_type[equip + " Parsed"]
        observed = actual_by_type.get(etype, pd.Series(0, index=reported_by_type.index))
        type_match &= expected.eq(observed.reindex(reported_by_type.index, fill_value=0))
    # Unknown equipment labels are also flagged.
    nonstandard = set(actual_by_type.columns) - {
        c.replace("FCL Equip ", "") for c in EQUIPMENT_COLUMNS
    }
    if nonstandard:
        for booking_id in actual_by_type.index:
            if any(actual_by_type.at[booking_id, t] > 0 for t in nonstandard):
                type_match.loc[booking_id] = False
    bookings["Equipment Types Reconcile"] = bookings["Consol"].map(type_match).fillna(False)
    bookings["Route Consistent"] = (
        ~bookings["Origin"].isin(["", "(MIXED)"])
        & ~bookings["Destination"].isin(["", "(MIXED)"])
    )
    bookings["Departure Consistent"] = bookings["ETD Values"].eq(1)
    bookings["Transit Days"] = (bookings["ETA"] - bookings["ETD"]).dt.days

    # Only ever join POs to bookings, never assign their SKUs to a container.
    booking_po = po_links[["Consol", "PO Number", "PO Found"]].drop_duplicates()
    matched_po = booking_po[booking_po["PO Found"]].copy()
    supplier_po = po[["Purchasing Document", "Supplier ID"]].drop_duplicates()
    purchase_group_po = po[["Purchasing Document", "Purchasing Group"]].drop_duplicates()
    site_po = po[["Purchasing Document", "Site"]].drop_duplicates()
    booking_supplier = matched_po.merge(
        supplier_po, left_on="PO Number", right_on="Purchasing Document", how="inner"
    )[["Consol", "Supplier ID"]].drop_duplicates()
    booking_supplier = booking_supplier[booking_supplier["Supplier ID"] != ""]

    booking_groups = matched_po.merge(
        purchase_group_po, left_on="PO Number", right_on="Purchasing Document", how="inner"
    )[["Consol", "Purchasing Group"]].drop_duplicates()
    booking_sites = matched_po.merge(
        site_po, left_on="PO Number", right_on="Purchasing Document", how="inner"
    )[["Consol", "Site"]].drop_duplicates()
    supplier_sets = (booking_supplier.groupby("Consol")["Supplier ID"]
                     .agg(lambda x: tuple(sorted(set(x)))).to_dict())
    group_sets = (booking_groups.groupby("Consol")["Purchasing Group"]
                  .agg(lambda x: tuple(sorted(set(x)))).to_dict())
    site_sets = (booking_sites.groupby("Consol")["Site"]
                 .agg(lambda x: tuple(sorted(set(x)))).to_dict())
    po_counts = matched_po.groupby("Consol")["PO Number"].nunique().to_dict()
    bookings["Supplier IDs"] = bookings["Consol"].map(lambda x: supplier_sets.get(x, ()))
    bookings["Supplier Count"] = bookings["Supplier IDs"].map(len)
    bookings["Purchasing Groups"] = bookings["Consol"].map(lambda x: group_sets.get(x, ()))
    bookings["Sites"] = bookings["Consol"].map(lambda x: site_sets.get(x, ()))
    bookings["Matched PO Count"] = bookings["Consol"].map(po_counts).fillna(0).astype(int)
    bookings["Single Supplier"] = bookings["Supplier IDs"].map(
        lambda x: x[0] if len(x) == 1 else ""
    )
    # Do not attribute containers from multi-supplier bookings to each supplier.
    single_supplier = bookings[bookings["Supplier Count"].eq(1)].copy()
    supplier_summary = single_supplier.groupby("Single Supplier").agg(
        **{
            "Bookings": ("Consol", "nunique"),
            "Associated Containers": ("Physical Containers", "sum"),
            "Matched PO References": ("Matched PO Count", "sum"),
        }
    ).reset_index().rename(columns={"Single Supplier": "Supplier ID"})
    supplier_summary = supplier_summary.sort_values(
        ["Bookings", "Supplier ID"], ascending=[False, True]
    ).reset_index(drop=True)
    supplier_summary["Share of Single-Supplier Bookings (%)"] = (
        supplier_summary["Bookings"] / max(1, supplier_summary["Bookings"].sum()) * 100
    )
    supplier_summary["Cumulative Share (%)"] = (
        supplier_summary["Share of Single-Supplier Bookings (%)"].cumsum()
    )
    supplier_summary.insert(0, "Rank", range(1, len(supplier_summary) + 1))

    po_reference_to_booking = booking_po.groupby("PO Number")["Consol"].nunique()
    split_po = po_reference_to_booking[po_reference_to_booking > 1]
    # PO duplicate-looking rows cannot be safely removed without a PO line identifier.
    po_duplicate_columns = [c for c in po_raw.columns if c in po.columns]
    duplicate_po_lines = int(po.duplicated(po_duplicate_columns).sum())
    po_invalid_qty = int((po["Order Quantity Parsed"].isna() | (po["Order Quantity Parsed"] <= 0)).sum())
    carton_rows = po["Order Unit Clean"].isin(["CTN", "CAR", "CARTON"])
    pack_invalid = int((carton_rows & (
        po["Pcs per Carton Parsed"].isna() |
        (po["Pcs per Carton Parsed"] <= 0)
    )).sum())
    pack_mismatch = int((carton_rows &
        po["Pcs per Carton Parsed"].notna() &
        po["Order Quantity Parsed"].notna() &
        po["Total Pcs Parsed"].notna() &
        ((po["Order Quantity Parsed"] * po["Pcs per Carton Parsed"]
          - po["Total Pcs Parsed"]).abs() > 0.01)
    ).sum())

    findings = [
        ("Shipment source rows", len(shipping)),
        ("Unique Consol bookings", len(bookings)),
        ("Distinct Consol Shipment references", shipping["Consol Shipment"].nunique()),
        ("SKU/PO source rows", len(po)),
        ("Distinct PO numbers linked", booking_po["PO Number"].nunique()),
        ("PO link references without a match", int((~po_links["PO Found"]).sum())),
        ("Shipment rows without a PO reference", len(missing_po_rows)),
        ("PO numbers appearing in multiple bookings", len(split_po)),
        ("Repeated identical shipment-PO links", repeated_link_count),
        ("Repeated-looking PO lines (not removed)", duplicate_po_lines),
        ("PO lines with missing/invalid order qty", po_invalid_qty),
        ("Carton-based PO lines with invalid pack-size", pack_invalid),
        ("Carton-based PO lines with mismatched piece totals", pack_mismatch),
        ("Total listed container references", len(container_links)),
        ("Repeated booking-container references", repeated_container_links),
        ("Distinct booking-container assignments", len(booking_containers)),
        ("Bookings with container count mismatches", int((~bookings["Equipment Reconciles"]).sum())),
        ("Bookings with equipment-type mismatches", int((~bookings["Equipment Types Reconcile"]).sum())),
        ("Container references not parsed", len(parse_issues)),
        ("Bookings with mixed/missing routes", int((~bookings["Route Consistent"]).sum())),
        ("Bookings with mixed/missing ETDs", int((~bookings["Departure Consistent"]).sum())),
        ("Shipping rows with missing ETD/ETA", int((shipping["ETD Parsed"].isna() | shipping["ETA Parsed"].isna()).sum())),
        ("Shipping rows with ETA before ETD", int((shipping["Transit Days"] < 0).sum())),
        ("Shipping rows with transit above 120 days", int((shipping["Transit Days"] > 120).sum())),
        ("Bookings linked to multiple suppliers", int((bookings["Supplier Count"] > 1).sum())),
        ("Bookings with no identifiable supplier", int((bookings["Supplier Count"] == 0).sum())),
    ]
    quality_summary = pd.DataFrame(findings, columns=["Check", "Count"])

    unmatched = po_links[~po_links["PO Found"]].copy()
    bad_bookings = bookings[(~bookings["Equipment Reconciles"])
                            | (~bookings["Equipment Types Reconcile"])
                            | (~bookings["Route Consistent"])
                            | (~bookings["Departure Consistent"])].copy()
    bad_dates = shipping[(shipping["ETD Parsed"].isna())
                         | (shipping["ETA Parsed"].isna())
                         | (shipping["Transit Days"] < 0)
                         | (shipping["Transit Days"] > 120)][
        ["Excel Row", "Consol", "Consol Shipment", "ETD Parsed", "ETA Parsed", "Transit Days"]
    ].copy()

    return {
        "shipping": shipping,
        "po": po,
        "bookings": bookings,
        "po_links": po_links,
        "booking_po": booking_po,
        "container_links": container_links,
        "booking_containers": booking_containers,
        "booking_supplier": booking_supplier,
        "supplier_summary": supplier_summary,
        "quality_summary": quality_summary,
        "unmatched_po": unmatched,
        "missing_po": pd.DataFrame(missing_po_rows),
        "container_parse_issues": pd.DataFrame(parse_issues),
        "bad_bookings": bad_bookings,
        "bad_dates": bad_dates,
        "split_po": split_po,
        "supplier_sets": supplier_sets,
    }


def relationship(a, b):
    sa = set(a)
    sb = set(b)
    if not sa or not sb:
        return "Supplier unverified"
    if len(sa) == len(sb) == 1 and sa == sb:
        return "Same supplier"
    if sa.isdisjoint(sb):
        return "Different suppliers"
    return "Mixed/overlapping suppliers"


def modes_label(modes):
    fcl = modes.count("FCL")
    lcl = modes.count("LCL")
    return f"{fcl} FCL + {lcl} LCL"


def eligible_bookings(bookings, origin="All", destination="All", start=None, end=None):
    valid = bookings[
        bookings["Transport"].eq("SEA")
        & bookings["Mode"].isin(["FCL", "LCL"])
        & bookings["Route Consistent"]
        & bookings["Departure Consistent"]
        & bookings["ETD"].notna()
    ].copy()
    if origin != "All":
        valid = valid[valid["Origin"] == origin]
    if destination != "All":
        valid = valid[valid["Destination"] == destination]
    if start is not None:
        valid = valid[valid["ETD"] >= pd.Timestamp(start)]
    if end is not None:
        valid = valid[valid["ETD"] <= pd.Timestamp(end)]
    return valid


def screen_pairs(bookings, window_days=14, origin="All", destination="All", cap=75000):
    data = eligible_bookings(bookings, origin, destination)
    pairs = []
    truncated = False
    for (o, d), frame in data.groupby(["Origin", "Destination"], sort=True):
        records = frame.sort_values(["ETD", "Consol"]).to_dict("records")
        for i, a in enumerate(records):
            for b in records[i + 1:]:
                days = (b["ETD"] - a["ETD"]).days
                if days > window_days:
                    break
                ids = sorted([a["Consol"], b["Consol"]])
                key = "|".join(ids)
                pairs.append({
                    "Candidate ID": "P-" + hashlib.sha256(key.encode()).hexdigest()[:12].upper(),
                    "Consol A": a["Consol"],
                    "Consol B": b["Consol"],
                    "Origin": o,
                    "Destination": d,
                    "ETD A": a["ETD"],
                    "ETD B": b["ETD"],
                    "ETD Gap (Days)": days,
                    "Mode Combination": modes_label([a["Mode"], b["Mode"]]),
                    "Supplier Relationship": relationship(a["Supplier IDs"], b["Supplier IDs"]),
                    "Supplier IDs A": ", ".join(a["Supplier IDs"]),
                    "Supplier IDs B": ", ".join(b["Supplier IDs"]),
                    "Containers A": a["Physical Containers"],
                    "Containers B": b["Physical Containers"],
                    "POs A": a["Matched PO Count"],
                    "POs B": b["Matched PO Count"],
                    "Review Status": "Route/date match only — loading and costs unverified",
                })
                if len(pairs) >= cap:
                    truncated = True
                    break
            if truncated:
                break
        if truncated:
            break
    columns = [
        "Candidate ID", "Consol A", "Consol B", "Origin", "Destination",
        "ETD A", "ETD B", "ETD Gap (Days)", "Mode Combination",
        "Supplier Relationship", "Supplier IDs A", "Supplier IDs B",
        "Containers A", "Containers B", "POs A", "POs B", "Review Status"
    ]
    result = pd.DataFrame(pairs, columns=columns)
    if not result.empty:
        frequency = Counter(result["Consol A"].tolist() + result["Consol B"].tolist())
        result["Overlaps Other Pair"] = (
            result["Consol A"].map(frequency).gt(1)
            | result["Consol B"].map(frequency).gt(1)
        )
        result = result.sort_values(
            ["ETD Gap (Days)", "Origin", "Consol A", "Consol B"]
        ).reset_index(drop=True)
    else:
        result["Overlaps Other Pair"] = pd.Series(dtype=bool)
    return result, truncated, len(data)


def screen_groups(bookings, window_days=14, group_size=3, origin="All", destination="All", cap=5000):
    """Bounded historical group discovery (3 or 4 bookings); no capacity assertions."""
    if group_size not in (3, 4):
        raise ValueError("Only 3- or 4-booking groups are supported")
    data = eligible_bookings(bookings, origin, destination)
    results = []
    truncated = False
    for (o, d), frame in data.groupby(["Origin", "Destination"], sort=True):
        records = frame.sort_values(["ETD", "Consol"]).to_dict("records")
        for i, anchor in enumerate(records):
            eligible = []
            for item in records[i + 1:]:
                if (item["ETD"] - anchor["ETD"]).days > window_days:
                    break
                eligible.append(item)
            if len(eligible) < group_size - 1:
                continue
            for picked in combinations(eligible, group_size - 1):
                group = (anchor,) + picked
                ids = tuple(sorted(b["Consol"] for b in group))
                key = "|".join(ids)
                all_sups = [tuple(b["Supplier IDs"]) for b in group]
                if all(len(s) == 1 for s in all_sups) and len({s[0] for s in all_sups}) == 1:
                    supplier_relation = "Same supplier"
                elif all(all_sups) and len(set().union(*map(set, all_sups))) > 1:
                    supplier_relation = "Multiple suppliers"
                else:
                    supplier_relation = "Unverified/mixed"
                results.append({
                    "Group ID": "G-" + hashlib.sha256(key.encode()).hexdigest()[:12].upper(),
                    "Consol Bookings": " | ".join(ids),
                    "Bookings in Group": group_size,
                    "Origin": o,
                    "Destination": d,
                    "Earliest ETD": min(b["ETD"] for b in group),
                    "Latest ETD": max(b["ETD"] for b in group),
                    "ETD Spread (Days)": (max(b["ETD"] for b in group) - min(b["ETD"] for b in group)).days,
                    "Mode Composition": modes_label([b["Mode"] for b in group]),
                    "Supplier Relationship": supplier_relation,
                    "Containers in Existing Bookings": sum(b["Physical Containers"] for b in group),
                    "Review Status": "Timing/route match only — capacity unknown",
                })
                if len(results) >= cap:
                    truncated = True
                    break
            if truncated:
                break
        if truncated:
            break
    return pd.DataFrame(results), truncated
