"""Messer Safety Stock Recommendation Tool - Phase 1A/1B.
Run: streamlit run app.py
Dependencies: streamlit pandas numpy openpyxl
Optional: messer_logo.png in the same folder.
"""
import io
import os
from datetime import datetime

import numpy as np
import pandas as pd
import streamlit as st

MARC = {"material": "Material", "plant": "Plnt", "mrp_type": "Typ",
        "controller": "MRPCn", "current_ss": "Safety Stock", "pdt": "PDT",
        "grt": "GRT", "trlt": "TRLT", "abc": "ABC"}
MB51 = {"material": "Material", "plant": "Plant", "type": "Movement Type",
        "date": "Posting Date", "qty": "Qty in unit of entry",
        "unit": "Unit of Entry", "description": "Material Description"}
Z = {"90%": 1.282, "95%": 1.645, "97.5%": 1.960, "99%": 2.326}
OUTBOUND = {601: "Customer", 641: "STO"}
REVERSALS = {602: 601, 642: 641}

st.set_page_config(page_title="Safety Stock Recommendation Tool", page_icon="📦", layout="wide")
st.markdown("""<style>h1,h2,h3{color:#134395} [data-testid='stMetricValue']{color:#134395}</style>""", unsafe_allow_html=True)
a, b = st.columns([1, 5])
with a:
    if os.path.isfile("messer_logo.png"):
        st.image("messer_logo.png", width=140)
with b:
    st.title("Safety Stock Recommendation Tool")
st.caption("Phase 1: plant-level demand and safety stock decision support. No SAP updates are performed.")


def key(s):
    """Normalize SAP identifiers without stripping leading zeros."""
    if pd.isna(s):
        return ""
    text = str(s).strip()
    return text[:-2] if text.endswith(".0") and text[:-2].isdigit() else text


@st.cache_data(show_spinner=False)
def read_excel(data):
    return pd.read_excel(io.BytesIO(data), dtype={"Material": str, "Plnt": str, "Plant": str})


def normalize(df, mapping, required, name):
    missing = [mapping[k] for k in required if mapping[k] not in df.columns]
    if missing:
        raise ValueError(f"{name}: missing required columns: {', '.join(missing)}")
    out = df.copy()
    for field in ("material", "plant"):
        out[mapping[field]] = out[mapping[field]].map(key)
    return out


def numeric(s):
    return pd.to_numeric(s, errors="coerce").fillna(0)


def analyze(marc, mb51, start, end, z, roles, min_weeks, lt_mode,
            dos_days, dos_policy, min_nonzero_weeks):
    """Analyze full Monday-Sunday weeks only. End is exclusive."""
    m = normalize(marc, MARC, ["material", "plant", "current_ss"], "MARC")
    x = normalize(mb51, MB51, ["material", "plant", "type", "date", "qty"], "MB51")
    for k in ("current_ss", "pdt", "grt", "trlt"):
        if MARC[k] not in m:
            m[MARC[k]] = 0
        m[MARC[k]] = numeric(m[MARC[k]])
    for k in ("mrp_type", "controller", "abc"):
        if MARC[k] not in m:
            m[MARC[k]] = ""
    if "Strategy Group" not in m:
        m["Strategy Group"] = ""
    if "Unit" not in m:
        m["Unit"] = ""
    x[MB51["type"]] = pd.to_numeric(x[MB51["type"]], errors="coerce")
    x[MB51["qty"]] = pd.to_numeric(x[MB51["qty"]], errors="coerce")
    x[MB51["date"]] = pd.to_datetime(x[MB51["date"]], errors="coerce")
    x = x[x[MB51["date"]].ge(start) & x[MB51["date"]].lt(end)].copy()
    x = x[x[MB51["type"]].isin([601, 602, 641, 642])].copy()
    x["Base type"] = x[MB51["type"]].replace(REVERSALS)
    # SAP MB51 sign conventions vary by extract. Normalize each movement to its
    # business direction; original outbound positive, reversal negative.
    x["Net outbound"] = x[MB51["qty"]].abs() * np.where(x[MB51["type"]].isin(REVERSALS), -1, 1)
    x["Signal"] = x["Base type"].map(OUTBOUND)
    x["Week"] = x[MB51["date"]].dt.to_period("W-SUN").dt.start_time
    weeks = pd.date_range(start, end - pd.Timedelta(days=1), freq="W-MON")
    if len(weeks) == 0:
        raise ValueError("No complete weeks in the selected period")
    grouped = x.groupby([MB51["material"], MB51["plant"], "Signal", "Week"], dropna=False)["Net outbound"].sum()
    # One plant may legitimately have both sales and STO demand. Never sum across plants.
    desc = {}
    if MB51["description"] in x:
        desc = x.dropna(subset=[MB51["description"]]).drop_duplicates([MB51["material"], MB51["plant"]]).set_index([MB51["material"], MB51["plant"]])[MB51["description"]].to_dict()
    unit_map = {}
    if MB51["unit"] in x:
        unit_map = x.dropna(subset=[MB51["unit"]]).drop_duplicates([MB51["material"], MB51["plant"]]).set_index([MB51["material"], MB51["plant"]])[MB51["unit"]].to_dict()
    duplicates = m.duplicated([MARC["material"], MARC["plant"]], keep=False)
    if duplicates.any():
        raise ValueError("MARC has duplicate Material + Plnt records. Deduplicate the extract before analysis.")
    rows, chart = [], {}
    for _, r in m.iterrows():
        mat, plant = r[MARC["material"]], r[MARC["plant"]]
        series = {}
        for signal in ("Customer", "STO"):
            try:
                values = grouped.loc[(mat, plant, signal)].reindex(weeks, fill_value=0).astype(float)
            except KeyError:
                values = pd.Series(0.0, index=weeks)
            series[signal] = values
        role = roles.get(plant, "Mixed")
        use = {"Customer-serving": ["Customer"], "Distribution": ["STO"],
               "Mixed": ["Customer", "STO"], "Filling/source": ["Customer", "STO"]}[role]
        selected = sum((series[s] for s in use), pd.Series(0.0, index=weeks))
        # A negative net week signals reversals that cannot safely be interpreted
        # as negative customer demand. Flag instead of silently clipping.
        neg = bool((selected < 0).any())
        valid = selected.clip(lower=0)
        active_weeks = int((valid > 0).sum())
        avg = float(valid.mean())
        sd = float(valid.std(ddof=1)) if len(valid) > 1 else np.nan
        cv = sd / avg if avg > 0 and pd.notna(sd) else np.nan
        trlt, pdt, grt = (float(r[MARC[k]]) for k in ("trlt", "pdt", "grt"))
        lt = (trlt if trlt > 0 else pdt + grt) if lt_mode == "TRLT with PDT+GRT fallback" else pdt + grt
        lt_note = "TRLT fallback" if lt_mode.startswith("TRLT") and trlt <= 0 and lt > 0 else ""
        ss = float(r[MARC["current_ss"]])
        strategy = key(r.get("Strategy Group", ""))
        # Strategy group is optional and must not be inferred from MRP type.
        planning = "MTO" if strategy == "20" else "MTS" if strategy == "40" else "Unclassified"
        raw_unit = r.get("Unit", "")
        unit = str(raw_unit).strip() if pd.notna(raw_unit) and str(raw_unit).strip() else str(unit_map.get((mat, plant), "")).strip()
        flags = []
        if planning != "MTS":
            flags.append("MTO: no automatic recommendation" if planning == "MTO" else "MTO/MTS not confirmed")
        if not unit:
            flags.append("Unit not confirmed")
        if lt <= 0:
            flags.append("Missing replenishment lead time")
        if len(weeks) < min_weeks:
            flags.append("Insufficient observation weeks")
        if active_weeks == 0:
            flags.append("No demand history")
        elif active_weeks < min_nonzero_weeks:
            flags.append("Intermittent demand: manual review")
        if neg:
            flags.append("Negative net week: review reversals")
        if any((series[s] < 0).any() for s in use):
            flags.append("Negative demand signal: review movements")
        if pd.isna(sd):
            flags.append("Insufficient variability data")
        if lt_note:
            flags.append(lt_note)
        # Report calculations even if blocked, but do not propose a master-data change.
        stat = z * sd * np.sqrt(lt / 7) if lt > 0 and pd.notna(sd) else np.nan
        dos = avg / 7 * dos_days
        calculated = float(np.ceil(stat)) if pd.notna(stat) else np.nan
        candidate = max(stat, dos) if dos_policy else stat
        eligible = planning == "MTS" and lt > 0 and len(weeks) >= min_weeks and active_weeks >= min_nonzero_weeks and not neg and pd.notna(candidate) and bool(unit)
        recommended = int(np.ceil(candidate)) if eligible else np.nan
        delta = recommended - ss if eligible else np.nan
        rows.append({"Material": mat, "Plant": plant, "Description": desc.get((mat, plant), ""),
                     "Unit": unit, "Plant Role": role, "Demand Used": " + ".join(use),
                     "ABC": r[MARC["abc"]], "MRP Type": r[MARC["mrp_type"]],
                     "MRP Controller": r[MARC["controller"]], "Strategy Group": strategy,
                     "Planning": planning, "Customer Qty": round(float(series["Customer"].sum()), 2),
                     "STO Qty": round(float(series["STO"].sum()), 2),
                     "Selected Net Qty": round(float(selected.sum()), 2),
                     "Weeks": len(weeks), "Active Weeks": active_weeks,
                     "Avg Weekly Demand": round(avg, 2), "Std Dev Weekly": round(sd, 2) if pd.notna(sd) else np.nan,
                     "CV": round(cv, 2) if pd.notna(cv) else np.nan,
                     "Lead Time (days)": round(lt, 2), "Calculated Stat SS": round(calculated, 0) if pd.notna(calculated) else np.nan,
                     "DoS Buffer": round(dos, 1), "Recommended SS": recommended,
                     "Current SS (MARC)": ss, "Delta": delta,
                     "Status": "Review required" if not eligible else "Recommendation for approval",
                     "Notes": "; ".join(flags)})
        chart[(mat, plant)] = pd.DataFrame({"Customer": series["Customer"], "STO": series["STO"], "Demand Used": valid})
    return pd.DataFrame(rows), chart, {"start": start, "end": end, "weeks": len(weeks), "movements": len(x)}


def export_excel(df, metadata, settings):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "Recommendations"
    ws.append(list(df.columns))
    for c in ws[1]:
        c.fill = PatternFill("solid", fgColor="134395")
        c.font = Font(color="FFFFFF", bold=True)
        c.alignment = Alignment(wrap_text=True)
    for row in df.itertuples(index=False, name=None):
        ws.append([None if pd.isna(v) else v for v in row])
    status_col = list(df.columns).index("Status") + 1
    for row in ws.iter_rows(min_row=2):
        if row[status_col - 1].value == "Review required":
            row[status_col - 1].fill = PatternFill("solid", fgColor="FCE4D6")
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    for i, name in enumerate(df.columns, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(42, max(13, len(name) + 3))
    notes = wb.create_sheet("Methodology")
    lines = ["Messer Safety Stock Recommendation Tool | Phase 1",
             f"Generated: {datetime.now():%Y-%m-%d %H:%M}",
             f"Window: {metadata['start'].date()} to {(metadata['end'] - pd.Timedelta(days=1)).date()}",
             f"Complete weeks: {metadata['weeks']}",
             f"Service level: {settings['service']}",
             f"Lead time: {settings['lt']}",
             f"DoS floor enabled: {settings['dos_policy']}, days: {settings['dos']}",
             "601 and 641 represent separate outbound streams; 602 and 642 are netted as reversals.",
             "Demand is never aggregated across plants. Demand signals are chosen by plant role.",
             "Stat SS = Z * sample standard deviation(weekly demand) * sqrt(lead time days / 7).",
             "Optional DoS floor = mean weekly demand / 7 * DoS days.",
             "The result is cycle-service safety stock, not a fill-rate guarantee.",
             "Zero weeks are included. Negative net weeks are flagged and block recommendation.",
             "Only strategy group 40 is automatically eligible; group 20 and unknown are reviewed.",
             "Replenishment lead time is assumed fixed. No lead-time variance is modeled.",
             "Quantity units must be consistent across MARC and MB51; validate manually.",
             "No demand or insufficient history does not trigger an automatic reduction to zero.",
             "No network pooling optimization is performed in Phase 1.",
             "Recommendations require Supply Chain approval before SAP changes."]
    for text in lines:
        notes.append([text])
    notes.column_dimensions["A"].width = 115
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


with st.sidebar:
    st.header("Parameters")
    service = st.selectbox("Cycle service level", list(Z), index=1)
    history = st.slider("Complete months of history", 3, 36, 12)
    min_weeks = st.number_input("Minimum observation weeks", 4, 104, 26)
    min_active = st.number_input("Minimum weeks with demand", 1, 52, 8)
    lt_mode = st.radio("Lead time source", ["TRLT with PDT+GRT fallback", "PDT+GRT"])
    dos_policy = st.checkbox("Apply Days of Supply minimum", value=False)
    dos = st.slider("Days of Supply floor", 5, 60, 15, 5, disabled=not dos_policy)
    delta_thr = st.number_input("Alignment threshold (stock units)", min_value=0, value=5)
    st.caption("Uses the last N *complete calendar months*, then excludes partial weeks at the edges.")

c1, c2 = st.columns(2)
with c1:
    mf = st.file_uploader("MARC extract (.xlsx)", type="xlsx")
with c2:
    xf = st.file_uploader("MB51 extract (.xlsx)", type="xlsx")

if not (mf and xf):
    st.info("Upload both Excel extracts. Optional MARC columns: Strategy Group, Unit, Typ, MRPCn, ABC, PDT, GRT, TRLT.")
    st.stop()

try:
    marc = read_excel(mf.getvalue())
    mb51 = read_excel(xf.getvalue())
    if MARC["plant"] not in marc:
        raise ValueError("MARC must contain Plnt")
    plants = sorted(marc[MARC["plant"]].map(key).dropna().unique().tolist())
    st.subheader("Plant demand roles")
    st.caption("Defaults to Mixed to avoid silently excluding a demand stream. Confirm each plant's role with Supply Chain.")
    role_df = pd.DataFrame({"Plant": plants, "Role": ["Mixed"] * len(plants)})
    edited = st.data_editor(role_df, hide_index=True, use_container_width=True,
                            disabled=["Plant"], column_config={"Role": st.column_config.SelectboxColumn(
                                "Role", options=["Mixed", "Customer-serving", "Distribution", "Filling/source"], required=True)})
    roles = dict(zip(edited["Plant"], edited["Role"]))
    # Last complete calendar month, measured relative to current local date.
    end_month = pd.Timestamp.today().normalize().replace(day=1)
    default_end = end_month - pd.Timedelta(days=1)
    end_date = st.date_input("Last complete month (choose any date within the month)", value=default_end.date())
    chosen_end = pd.Timestamp(end_date).replace(day=1) + pd.offsets.MonthBegin(1)
    if chosen_end > end_month:
        st.error("Select a fully completed calendar month.")
        st.stop()
    start_month = chosen_end - pd.DateOffset(months=history)
    # Restrict to fully completed Monday-Sunday weeks within the month window.
    start = start_month + pd.Timedelta(days=(7 - start_month.weekday()) % 7)
    end = chosen_end - pd.Timedelta(days=chosen_end.weekday())
    if end <= start:
        st.error("Selected window contains no complete weeks.")
        st.stop()
    st.caption(f"Calculation window: {start:%Y-%m-%d} through {(end - pd.Timedelta(days=1)):%Y-%m-%d} (complete weeks only)")
    result, charts, meta = analyze(marc, mb51, start, end, Z[service], roles, min_weeks,
                                   lt_mode, dos, dos_policy, min_active)
    st.subheader("Summary")
    approved = result["Status"].eq("Recommendation for approval")
    under = int((result.loc[approved, "Delta"] > delta_thr).sum())
    over = int((result.loc[approved, "Delta"] < -delta_thr).sum())
    aligned = int(approved.sum()) - under - over
    cols = st.columns(5)
    for col, label, value in zip(cols, ["Plant-materials", "Increase candidate", "Aligned", "Decrease candidate", "Review required"],
                                 [len(result), under, aligned, over, int((~approved).sum())]):
        col.metric(label, value)
    st.warning("Increase/decrease refers to the SAP safety stock parameter, not current physical inventory. Validate units, plant roles, reversals, and supply lead times before approval.")
    st.subheader("Recommendations")
    status_filter = st.multiselect("Status", sorted(result["Status"].unique()))
    view = result[result["Status"].isin(status_filter)] if status_filter else result
    st.dataframe(view, use_container_width=True, hide_index=True, height=500)
    st.subheader("Material + plant drill-down")
    choices = [(r["Material"], r["Plant"]) for _, r in result.iterrows()]
    if choices:
        selected = st.selectbox("Material / plant", choices, format_func=lambda p: f"{p[0]} | {p[1]}")
        st.bar_chart(charts[selected][["Customer", "STO", "Demand Used"]], height=290)
        st.dataframe(result[(result["Material"] == selected[0]) & (result["Plant"] == selected[1])], hide_index=True)
    st.download_button("Download formatted Excel", export_excel(result, meta, {"service": service, "lt": lt_mode, "dos_policy": dos_policy, "dos": dos}),
                       file_name=f"SS_Recommendations_{datetime.now():%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
except (ValueError, KeyError, TypeError) as exc:
    st.error(f"Cannot analyze these extracts: {exc}")
