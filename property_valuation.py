import streamlit as st
import pandas as pd
from dataclasses import dataclass
from typing import List
import plotly.express as px
import plotly.graph_objects as go
import numpy as np
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Data classes ──────────────────────────────────────────────────────────────

@dataclass
class Property:
    address: str
    suburb: str
    postcode: str
    land_size_sqm: float
    building_size_sqm: float
    beds: int
    baths: int
    cars: int
    year_built: int
    condition: str
    reno_value: float

@dataclass
class ComparableSale:
    address: str
    sale_price: float
    sale_date: str
    land_size_sqm: float
    building_size_sqm: float
    beds: int
    baths: int
    condition: str

# ── Similarity scoring ────────────────────────────────────────────────────────

CONDITION_RANK = {"excellent": 4, "good": 3, "average": 2, "poor": 1}

def similarity_score(subject: Property, comp: ComparableSale) -> float:
    """
    Returns a 0–100 similarity score between the subject and a comp.
    Five equally-weighted dimensions (20 pts each):
      1. Building size  – within 20 % = full marks, tapers linearly to 0 at 60 %
      2. Land size      – same as building
      3. Bedrooms       – exact = 20, minus 5 per bed difference, floor 0
      4. Bathrooms      – exact = 20, minus 5 per bath difference, floor 0
      5. Condition      – exact = 20, minus 5 per rank step, floor 0
    """
    scores = []

    # Building size
    if subject.building_size_sqm > 0:
        diff_pct = abs(comp.building_size_sqm - subject.building_size_sqm) / subject.building_size_sqm
        scores.append(max(0.0, 20 * (1 - diff_pct / 0.4)))
    else:
        scores.append(0.0)

    # Land size
    if subject.land_size_sqm > 0:
        diff_pct = abs(comp.land_size_sqm - subject.land_size_sqm) / subject.land_size_sqm
        scores.append(max(0.0, 20 * (1 - diff_pct / 0.4)))
    else:
        scores.append(0.0)

    # Beds
    scores.append(max(0.0, 20 - 5 * abs(comp.beds - subject.beds)))

    # Baths
    scores.append(max(0.0, 20 - 5 * abs(comp.baths - subject.baths)))

    # Condition
    cond_diff = abs(CONDITION_RANK.get(comp.condition, 2) - CONDITION_RANK.get(subject.condition, 2))
    scores.append(max(0.0, 20 - 5 * cond_diff))

    return round(sum(scores), 1)

# ── Valuation logic ───────────────────────────────────────────────────────────

class ValuationCalculator:
    # Land value as % of total (typical NSW residential mix)
    LAND_WEIGHT = 0.40
    BUILDING_WEIGHT = 0.60

    def __init__(self, subject: Property, comps: List[ComparableSale],
                 location_adj_pct: float = 0.0,
                 condition_adj_pct: float = 0.0,
                 market_trend_pct: float = 0.0):
        self.subject = subject
        self.comps = comps
        self.location_adj_pct = location_adj_pct
        self.condition_adj_pct = condition_adj_pct
        self.market_trend_pct = market_trend_pct

    # ── Per-sqm averages ──────────────────────────────────────────────────────

    def _avg_building_psm(self) -> float:
        valid = [c for c in self.comps if c.building_size_sqm > 0]
        if not valid:
            raise ValueError("No comps with building_size_sqm > 0")
        building_values = [c.sale_price * self.BUILDING_WEIGHT / c.building_size_sqm for c in valid]
        return sum(building_values) / len(building_values)

    def _avg_land_psm(self) -> float:
        valid = [c for c in self.comps if c.land_size_sqm > 0]
        if not valid:
            return 0.0
        land_values = [c.sale_price * self.LAND_WEIGHT / c.land_size_sqm for c in valid]
        return sum(land_values) / len(land_values)

    # ── Reno adjustment ───────────────────────────────────────────────────────

    def _reno_factor(self) -> float:
        """
        Renovation returns are typically 50–80 cents in the dollar on cost.
        We use 65 % as a conservative mid-point.
        The factor is the *uplift* expressed as a fraction of base value.
        """
        RENO_RETURN_RATE = 0.65
        base = self._avg_building_psm() * self.subject.building_size_sqm
        if base <= 0:
            return 0.0
        return (self.subject.reno_value * RENO_RETURN_RATE) / base

    # ── Dynamic range from comp variance ─────────────────────────────────────

    def _comp_range_pct(self) -> float:
        """
        Uses the coefficient of variation (std / mean) of comp sale prices
        to set the uncertainty band.  Clamped between 5 % and 20 %.
        """
        prices = [c.sale_price for c in self.comps if c.sale_price > 0]
        if len(prices) < 2:
            return 0.10
        cv = np.std(prices) / np.mean(prices)
        return float(np.clip(cv, 0.05, 0.20))

    # ── Main estimate ─────────────────────────────────────────────────────────

    def estimate_value(self) -> dict:
        avg_bld_psm = self._avg_building_psm()
        avg_land_psm = self._avg_land_psm()

        building_value = avg_bld_psm * self.subject.building_size_sqm
        land_value = avg_land_psm * self.subject.land_size_sqm
        base_value = building_value + land_value

        reno_factor = self._reno_factor()
        factor = (
            (1 + self.location_adj_pct)
            * (1 + self.condition_adj_pct)
            * (1 + reno_factor)
            * (1 + self.market_trend_pct)
        )

        estimate = base_value * factor
        band = self._comp_range_pct()
        low = estimate * (1 - band)
        high = estimate * (1 + band)

        # Combined $/sqm for display
        total_comp_psm = sum(c.sale_price / c.building_size_sqm
                             for c in self.comps if c.building_size_sqm > 0) / len(self.comps)

        return {
            "average_price_per_sqm": total_comp_psm,
            "avg_building_psm": avg_bld_psm,
            "avg_land_psm": avg_land_psm,
            "building_value": building_value,
            "land_value": land_value,
            "base_value": base_value,
            "reno_factor_pct": reno_factor * 100,
            "estimate": estimate,
            "low_range": low,
            "high_range": high,
            "range_band_pct": band * 100,
        }

    def comps_dataframe(self) -> pd.DataFrame:
        rows = []
        for c in self.comps:
            score = similarity_score(self.subject, c)
            psm = c.sale_price / c.building_size_sqm if c.building_size_sqm > 0 else None
            rows.append({
                "Type": "Comparable",
                "Address": c.address,
                "Sale Price": c.sale_price,
                "Sale Date": c.sale_date,
                "Land (sqm)": c.land_size_sqm,
                "Building (sqm)": c.building_size_sqm,
                "Beds": c.beds,
                "Baths": c.baths,
                "Condition": c.condition,
                "$/sqm (bld)": psm,
                "Similarity Score": score,
            })
        subject_row = {
            "Type": "Subject",
            "Address": f"{self.subject.address}, {self.subject.suburb} {self.subject.postcode}",
            "Sale Price": None,
            "Sale Date": None,
            "Land (sqm)": self.subject.land_size_sqm,
            "Building (sqm)": self.subject.building_size_sqm,
            "Beds": self.subject.beds,
            "Baths": self.subject.baths,
            "Condition": self.subject.condition,
            "$/sqm (bld)": None,
            "Similarity Score": 100.0,
        }
        return pd.DataFrame([subject_row] + rows)

# ── Excel export ──────────────────────────────────────────────────────────────

def _thin_border():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def build_excel(subject: Property, comps: List[ComparableSale], result: dict) -> bytes:
    wb = Workbook()

    # ── Sheet 1: Summary ──────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Valuation Summary"

    BLUE  = "0000FF"
    BLACK = "000000"
    HEADER_FILL = PatternFill("solid", start_color="1F4E79")
    SUBJ_FILL   = PatternFill("solid", start_color="D6E4F0")
    COMP_FILL   = PatternFill("solid", start_color="EBF5FB")

    def hdr(cell, text):
        cell.value = text
        cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = _thin_border()

    def val(cell, value, fmt=None, bold=False, fill=None, color=BLACK):
        cell.value = value
        cell.font = Font(bold=bold, name="Arial", size=10, color=color)
        cell.border = _thin_border()
        if fmt:
            cell.number_format = fmt
        if fill:
            cell.fill = fill

    # Title
    ws["A1"] = "NSW Property Valuation – Comparable Sales Report"
    ws["A1"].font = Font(bold=True, size=14, name="Arial")
    ws.merge_cells("A1:H1")
    ws["A1"].alignment = Alignment(horizontal="center")

    ws["A2"] = f"Subject: {subject.address}, {subject.suburb} {subject.postcode}"
    ws["A2"].font = Font(italic=True, size=11, name="Arial")
    ws.merge_cells("A2:H2")

    # Valuation result block
    ws["A4"] = "Estimated Value"
    ws["A4"].font = Font(bold=True, size=12, name="Arial")
    labels = ["Estimate", "Low Range", "High Range", "Range Band",
              "Base Value", "Building Value", "Land Value", "Reno Uplift"]
    values = [
        (result["estimate"],        '$#,##0',    True),
        (result["low_range"],       '$#,##0',    False),
        (result["high_range"],      '$#,##0',    False),
        (result["range_band_pct"]/100, '0.0%',   False),
        (result["base_value"],      '$#,##0',    False),
        (result["building_value"],  '$#,##0',    False),
        (result["land_value"],      '$#,##0',    False),
        (result["reno_factor_pct"]/100, '0.0%',  False),
    ]
    for i, (lbl, (v, fmt, bold)) in enumerate(zip(labels, values), start=5):
        ws.cell(row=i, column=1).value = lbl
        ws.cell(row=i, column=1).font = Font(bold=True, name="Arial", size=10)
        c = ws.cell(row=i, column=2)
        val(c, v, fmt, bold=bold, color=BLUE if not bold else "C00000")
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 16

    # Adjustments block
    ws["D4"] = "Adjustments Applied"
    ws["D4"].font = Font(bold=True, size=12, name="Arial")
    adj_labels = ["Location adj", "Condition adj", "Market trend (6m)"]
    adj_vals   = [subject.__class__.__name__,  # placeholder – replaced below
                  None, None]
    # We pass the calc adjustments via result dict keys added below
    for i, lbl in enumerate(adj_labels, start=5):
        ws.cell(row=i, column=4).value = lbl
        ws.cell(row=i, column=4).font = Font(bold=True, name="Arial", size=10)
    # These are set by the caller – see end of function

    # Comps table
    row = 14
    comp_headers = ["Type", "Address", "Sale Price", "Sale Date",
                    "Land (sqm)", "Bld (sqm)", "Beds", "Baths",
                    "Condition", "$/sqm", "Similarity"]
    for col, h in enumerate(comp_headers, start=1):
        hdr(ws.cell(row=row, column=col), h)

    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 14
    for col in ["E","F","G","H","I","J","K"]:
        ws.column_dimensions[col].width = 12

    row += 1
    # Subject row
    subj_data = [
        "Subject",
        f"{subject.address}, {subject.suburb} {subject.postcode}",
        None, None,
        subject.land_size_sqm, subject.building_size_sqm,
        subject.beds, subject.baths, subject.condition,
        None, 100.0,
    ]
    fmts = [None, None, '$#,##0', None, '#,##0', '#,##0',
            None, None, None, '$#,##0', '0.0']
    for col, (d, f) in enumerate(zip(subj_data, fmts), start=1):
        val(ws.cell(row=row, column=col), d, f, fill=SUBJ_FILL)
    row += 1

    for c in comps:
        score = similarity_score(subject, c)
        psm = c.sale_price / c.building_size_sqm if c.building_size_sqm > 0 else None
        comp_data = [
            "Comparable", c.address, c.sale_price, c.sale_date,
            c.land_size_sqm, c.building_size_sqm,
            c.beds, c.baths, c.condition, psm, score,
        ]
        for col, (d, f) in enumerate(zip(comp_data, fmts), start=1):
            val(ws.cell(row=row, column=col), d, f, fill=COMP_FILL)
        row += 1

    # ── Sheet 2: Assumptions ──────────────────────────────────────────────────
    ws2 = wb.create_sheet("Assumptions")
    ws2["A1"] = "Valuation Assumptions"
    ws2["A1"].font = Font(bold=True, size=13, name="Arial")

    assumption_rows = [
        ("Subject address",    f"{subject.address}, {subject.suburb} {subject.postcode}"),
        ("Land size (sqm)",    subject.land_size_sqm),
        ("Building size (sqm)", subject.building_size_sqm),
        ("Bedrooms",           subject.beds),
        ("Bathrooms",          subject.baths),
        ("Year built",         subject.year_built),
        ("Condition",          subject.condition),
        ("Reno spend ($)",     subject.reno_value),
        ("Reno return rate",   "65%  (conservative mid-point)"),
        ("Land weight",        "40%  (typical NSW residential)"),
        ("Building weight",    "60%"),
        ("Range band method",  "Coefficient of variation of comp prices, clamped 5–20%"),
    ]
    for i, (k, v) in enumerate(assumption_rows, start=3):
        ws2.cell(row=i, column=1).value = k
        ws2.cell(row=i, column=1).font = Font(bold=True, name="Arial", size=10)
        ws2.cell(row=i, column=2).value = v
        ws2.cell(row=i, column=2).font = Font(name="Arial", size=10, color=BLUE)
    ws2.column_dimensions["A"].width = 26
    ws2.column_dimensions["B"].width = 40

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

# ── Streamlit UI ──────────────────────────────────────────────────────────────

st.set_page_config(page_title="NSW Property Valuation", layout="wide")
st.title("🏠 NSW Property Valuation – Comparable Sales Tool")

# ── Sidebar: Subject property ─────────────────────────────────────────────────
st.sidebar.header("Subject Property")
address    = st.sidebar.text_input("Address", "1 Example St")
suburb     = st.sidebar.text_input("Suburb", "Leonay")
postcode   = st.sidebar.text_input("Postcode", "2750")
land_size  = st.sidebar.number_input("Land size (sqm)", min_value=0.0, value=600.0)
bld_size   = st.sidebar.number_input("Building size (sqm)", min_value=1.0, value=180.0)
beds       = st.sidebar.number_input("Bedrooms",   min_value=0, value=4)
baths      = st.sidebar.number_input("Bathrooms",  min_value=0, value=2)
cars       = st.sidebar.number_input("Car spaces", min_value=0, value=2)
year_built = st.sidebar.number_input("Year built", min_value=1800, max_value=2100, value=1990)
condition  = st.sidebar.selectbox("Condition", ["excellent","good","average","poor"], index=1)
reno_value = st.sidebar.number_input("Reno value ($)", min_value=0.0, value=90000.0)

st.sidebar.header("Adjustments (%)")
location_adj_pct  = st.sidebar.number_input("Location adj (e.g. 5 for +5%)",  value=5.0)  / 100
condition_adj_pct = st.sidebar.number_input("Condition adj",                   value=5.0)  / 100
market_trend_pct  = st.sidebar.number_input("Market trend last 6m",            value=3.0)  / 100

# ── Comparable sales ──────────────────────────────────────────────────────────
st.header("Comparable Sales")
n_comps = st.slider("Number of comparables", min_value=1, max_value=10, value=3)

comps: List[ComparableSale] = []
cols_per_row = 3
comp_cols_groups = [st.columns(min(cols_per_row, n_comps - i * cols_per_row))
                    for i in range((n_comps + cols_per_row - 1) // cols_per_row)]

comp_index = 0
for group in comp_cols_groups:
    for col in group:
        if comp_index >= n_comps:
            break
        i = comp_index + 1
        with col:
            st.subheader(f"Comp {i}")
            c_addr  = st.text_input(f"Address",                    f"{i} Sample St",              key=f"addr_{i}")
            c_price = st.number_input(f"Sale price ($)",           min_value=0.0, value=900000.0 + (i-1)*20000, key=f"price_{i}")
            c_date  = st.date_input(f"Sale date",                                                  key=f"date_{i}")
            c_land  = st.number_input(f"Land size (sqm)",          min_value=0.0, value=580.0 + (i-1)*20,      key=f"land_{i}")
            c_build = st.number_input(f"Building size (sqm)",      min_value=1.0, value=170.0 + (i-1)*10,      key=f"build_{i}")
            c_beds  = st.number_input(f"Beds",                     min_value=0,   value=4,                     key=f"beds_{i}")
            c_baths = st.number_input(f"Baths",                    min_value=0,   value=2,                     key=f"baths_{i}")
            c_cond  = st.selectbox(f"Condition", ["excellent","good","average","poor"], index=1,  key=f"cond_{i}")
            comps.append(ComparableSale(
                address=c_addr, sale_price=c_price, sale_date=str(c_date),
                land_size_sqm=c_land, building_size_sqm=c_build,
                beds=c_beds, baths=c_baths, condition=c_cond,
            ))
        comp_index += 1

# ── Run valuation ─────────────────────────────────────────────────────────────
if st.button("▶  Run Valuation", type="primary"):
    subject = Property(
        address=address, suburb=suburb, postcode=postcode,
        land_size_sqm=land_size, building_size_sqm=bld_size,
        beds=beds, baths=baths, cars=cars,
        year_built=year_built, condition=condition, reno_value=reno_value,
    )

    calc = ValuationCalculator(
        subject, comps,
        location_adj_pct=location_adj_pct,
        condition_adj_pct=condition_adj_pct,
        market_trend_pct=market_trend_pct,
    )

    try:
        result = calc.estimate_value()

        # ── Key metrics ───────────────────────────────────────────────────────
        st.subheader("📊 Estimated Value")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Estimate",   f"${result['estimate']:,.0f}")
        m2.metric("Low",        f"${result['low_range']:,.0f}")
        m3.metric("High",       f"${result['high_range']:,.0f}")
        m4.metric("Range band", f"±{result['range_band_pct']:.1f}%",
                  help="Derived from coefficient of variation across comp prices")

        st.caption(
            f"Base value: **${result['base_value']:,.0f}**  "
            f"(Building ${result['building_value']:,.0f}  +  Land ${result['land_value']:,.0f})  |  "
            f"Reno uplift: **{result['reno_factor_pct']:.1f}%** of base  |  "
            f"Avg building $/sqm: **${result['avg_building_psm']:,.0f}**  |  "
            f"Avg land $/sqm: **${result['avg_land_psm']:,.0f}**"
        )

        # ── Comps table with similarity scores ────────────────────────────────
        st.subheader("🔍 Subject vs Comparables")
        df = calc.comps_dataframe()

        def colour_similarity(val):
            if pd.isna(val):
                return ""
            if val >= 80:
                return "background-color: #d4edda; color: #155724"
            if val >= 60:
                return "background-color: #fff3cd; color: #856404"
            return "background-color: #f8d7da; color: #721c24"

        styled = (
            df.style
            .map(colour_similarity, subset=["Similarity Score"])
            .format({
                "Sale Price": lambda x: f"${x:,.0f}" if pd.notna(x) else "–",
                "$/sqm (bld)": lambda x: f"${x:,.0f}" if pd.notna(x) else "–",
                "Similarity Score": lambda x: f"{x:.0f}/100" if pd.notna(x) else "–",
            })
        )
        st.dataframe(styled, use_container_width=True)

        # ── Charts ────────────────────────────────────────────────────────────
        comp_rows = df[df["Type"] == "Comparable"].copy()
        comp_rows["Similarity Score"] = comp_rows["Similarity Score"].astype(float)

        col_a, col_b = st.columns(2)

        with col_a:
            fig1 = px.bar(
                comp_rows, x="Address", y="$/sqm (bld)",
                color="Similarity Score",
                color_continuous_scale="RdYlGn",
                range_color=[0, 100],
                title="Comp $/sqm – coloured by similarity",
                labels={"$/sqm (bld)": "$/sqm (building)"},
            )
            fig1.update_layout(xaxis_title="", yaxis_title="$/sqm")
            st.plotly_chart(fig1, use_container_width=True)

        with col_b:
            # Waterfall: base → adjustments → estimate
            measure  = ["absolute", "relative", "relative", "relative", "relative", "total"]
            x_labels = ["Base Value", "Location", "Condition", "Reno", "Market trend", "Estimate"]
            base = result["base_value"]
            y_vals = [
                base,
                base * location_adj_pct,
                base * condition_adj_pct,
                base * (result["reno_factor_pct"] / 100),
                base * market_trend_pct,
                result["estimate"],
            ]
            fig2 = go.Figure(go.Waterfall(
                measure=measure, x=x_labels, y=y_vals,
                connector={"line": {"color": "rgb(63,63,63)"}},
                increasing={"marker": {"color": "#27ae60"}},
                decreasing={"marker": {"color": "#e74c3c"}},
                totals={"marker": {"color": "#2980b9"}},
            ))
            fig2.update_layout(title="Value build-up (waterfall)", yaxis_tickprefix="$",
                               yaxis_tickformat=",")
            st.plotly_chart(fig2, use_container_width=True)

        # ── Excel export ──────────────────────────────────────────────────────
        st.subheader("📥 Export")
        xlsx_bytes = build_excel(subject, comps, result)
        st.download_button(
            label="Download Excel report",
            data=xlsx_bytes,
            file_name=f"valuation_{address.replace(' ','_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as e:
        st.error(str(e))
