"""Messer Safety Stock Recommendation Tool | Phase 1A/1B.
Run: pip install streamlit pandas numpy openpyxl
     streamlit run app.py
Optional: place messer_logo.png alongside app.py.

Inputs: plant-level MARC-style export and MB51 601/641-only export.
Outputs are review candidates, never automatic SAP changes.
"""
import io
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st

BLUE = '#134395'
Z_SCORES = {'90%': 1.282, '95%': 1.645, '97.5%': 1.960, '99%': 2.326}
ROLES = ['Mixed', 'Customer-serving', 'Distribution', 'Filling/source']
DEMAND_BY_ROLE = {
    'Mixed': ['Customer', 'STO'],
    'Customer-serving': ['Customer'],
    'Distribution': ['STO'],
    'Filling/source': ['Customer', 'STO'],
}

st.set_page_config(page_title='Safety Stock Recommendation Tool', page_icon='📦', layout='wide')
st.markdown(f'<style>h1,h2,h3{{color:{BLUE}}}</style>', unsafe_allow_html=True)
logo = Path(__file__).with_name('messer_logo.png')
if logo.exists():
    st.image(str(logo), width=145)
st.title('Safety Stock Recommendation Tool')
st.caption('Plant-level A-product analysis | SAP MARC + MB51 | Preliminary decision support')


def material_key(value):
    if pd.isna(value):
        return ''
    text = str(value).strip()
    return text[:-2] if text.endswith('.0') and text[:-2].isdigit() else text


@st.cache_data(show_spinner=False)
def load_xlsx(contents):
    # Read as text first to preserve leading zeroes in SAP identifiers.
    return pd.read_excel(io.BytesIO(contents), dtype=str)


def require_columns(frame, names, label):
    missing = [name for name in names if name not in frame.columns]
    if missing:
        raise ValueError(f'{label}: missing columns: {", ".join(missing)}')


def number(values):
    return pd.to_numeric(values, errors='coerce')


def calculate(marc, mb51, start, end, roles, z, min_weeks,
              min_active_weeks, lt_source, dos_floor, dos_days,
              strategy_column, unit_column):
    """Calculate by material + plant over complete Monday-Sunday weeks.

    The source contains ONLY 601/641, so gross issues are not reversal-adjusted.
    All quantities must be verified as comparable base stock units.
    """
    require_columns(marc, ['Material', 'Plnt', 'Safety Stock'], 'MARC')
    require_columns(mb51, ['Material', 'Plant', 'Movement Type', 'Posting Date', 'Quantity'], 'MB51')
    m, x = marc.copy(), mb51.copy()
    for frame, plant_field in [(m, 'Plnt'), (x, 'Plant')]:
        frame['Material'] = frame['Material'].map(material_key)
        frame[plant_field] = frame[plant_field].map(material_key)
    if m.duplicated(['Material', 'Plnt']).any():
        raise ValueError('MARC has duplicate Material + Plnt rows; remove duplicates first.')

    for field in ['Safety Stock', 'PDT', 'GRT', 'TRLT']:
        if field not in m.columns:
            m[field] = '0'
        m[field] = number(m[field]).fillna(0)
    for field in ['ABC', 'Typ', 'MRPCn', 'ProcType', 'SPT', 'Reorder Point',
                  'Fix. lot size', 'Min. Lot Sze', 'Max. Lot Size', 'Rounding val.']:
        if field not in m.columns:
            m[field] = ''

    x['Movement Type'] = number(x['Movement Type'])
    x['Quantity'] = number(x['Quantity'])
    x['Posting Date'] = pd.to_datetime(x['Posting Date'], errors='coerce')
    x = x.loc[x['Posting Date'].ge(start) & x['Posting Date'].lt(end) &
              x['Movement Type'].isin([601, 641])].copy()
    bad_quantity = x['Quantity'].isna().sum()
    x = x.dropna(subset=['Quantity'])
    x['Signal'] = x['Movement Type'].map({601: 'Customer', 641: 'STO'})
    # For SAP goods issues, sign conventions differ between exports.
    # With 601/641 only, use magnitude; flag this as gross (not net) demand.
    x['Outbound Qty'] = x['Quantity'].abs()
    x['Week'] = x['Posting Date'].dt.to_period('W-SUN').dt.start_time
    weeks = pd.date_range(start, end - pd.Timedelta(days=1), freq='W-MON')
    if len(weeks) < 2:
        raise ValueError('Select an observation period with at least two complete weeks.')
    sums = x.groupby(['Material', 'Plant', 'Signal', 'Week'])['Outbound Qty'].sum()
    descriptions = {}
    if 'Material Description' in x:
        descriptions = (x.dropna(subset=['Material Description'])
                        .drop_duplicates(['Material', 'Plant'])
                        .set_index(['Material', 'Plant'])['Material Description'].to_dict())
    observed_units = {}
    if 'Unit of Entry' in x:
        observed_units = (x.groupby(['Material', 'Plant'])['Unit of Entry']
                          .agg(lambda s: sorted(set(s.dropna().astype(str).str.strip()) - {''})).to_dict())

    rows, charts = [], {}
    for _, r in m.iterrows():
        mat, plant = r['Material'], r['Plnt']
        streams = {}
        for signal in ['Customer', 'STO']:
            try:
                stream = sums.loc[(mat, plant, signal)].reindex(weeks, fill_value=0)
            except KeyError:
                stream = pd.Series(0.0, index=weeks)
            streams[signal] = stream.astype(float)
        role = roles.get(plant, 'Mixed')
        signals = DEMAND_BY_ROLE[role]
        selected = sum((streams[s] for s in signals), pd.Series(0.0, index=weeks))
        avg = float(selected.mean())
        sd = float(selected.std(ddof=1))
        active = int((selected > 0).sum())
        cv = sd / avg if avg > 0 else np.nan
        lt = (float(r['TRLT']) if r['TRLT'] > 0 else float(r['PDT'] + r['GRT'])) \
            if lt_source == 'TRLT with PDT+GRT fallback' else float(r['PDT'] + r['GRT'])
        strategy = material_key(r.get(strategy_column, '')) if strategy_column else ''
        classification = {'20': 'MTO', '40': 'MTS'}.get(strategy, 'Unclassified')
        units = observed_units.get((mat, plant), [])
        master_unit = material_key(r.get(unit_column, '')) if unit_column else ''
        # Without verified MARC base UoM, never assume MB51 entry unit matches SAP stock unit.
        unit_ok = bool(master_unit and len(units) == 1 and master_unit == units[0])
        flags = []
        if classification != 'MTS':
            flags.append('MTO excluded' if classification == 'MTO' else 'MTS not verified')
        if not unit_ok:
            flags.append('Units not verified or differ')
        if lt <= 0:
            flags.append('Missing lead time')
        if len(weeks) < min_weeks:
            flags.append('Insufficient observation weeks')
        if active == 0:
            flags.append('No recorded demand')
        elif active < min_active_weeks:
            flags.append('Intermittent demand: review')
        if lt_source.startswith('TRLT') and r['TRLT'] <= 0 and lt > 0:
            flags.append('TRLT fallback used')
        stat = z * sd * np.sqrt(lt / 7) if lt > 0 else np.nan
        dos = avg / 7 * dos_days
        candidate = max(stat, dos) if dos_floor and pd.notna(stat) else stat
        eligible = (classification == 'MTS' and unit_ok and lt > 0 and
                    len(weeks) >= min_weeks and active >= min_active_weeks and
                    pd.notna(candidate))
        recommended = int(np.ceil(candidate)) if eligible else np.nan
        current = float(r['Safety Stock'])
        rows.append({
            'Material': mat, 'Plant': plant,
            'Description': descriptions.get((mat, plant), ''), 'Plant Role': role,
            'Demand Used': ' + '.join(signals), 'ABC': r['ABC'],
            'MRP Type': r['Typ'], 'MRP Controller': r['MRPCn'],
            'ProcType': r['ProcType'], 'SPT': r['SPT'],
            'Strategy Group': strategy, 'Planning': classification,
            'MARC Unit': master_unit, 'MB51 Units': ', '.join(units),
            'Customer 601 Qty': round(float(streams['Customer'].sum()), 2),
            'STO 641 Qty': round(float(streams['STO'].sum()), 2),
            'Demand Used Qty': round(float(selected.sum()), 2),
            'Weeks': len(weeks), 'Active Weeks': active,
            'Avg Weekly Demand': round(avg, 2), 'Std Dev Weekly': round(sd, 2),
            'CV': round(cv, 2) if pd.notna(cv) else np.nan,
            'Lead Time Days': round(lt, 2), 'Statistical SS': round(stat, 2) if pd.notna(stat) else np.nan,
            'DoS Buffer': round(dos, 2), 'Current SS': current,
            'Recommended SS': recommended,
            'Delta': recommended - current if eligible else np.nan,
            'Reorder Point': r['Reorder Point'], 'Fix. lot size': r['Fix. lot size'],
            'Min. Lot Sze': r['Min. Lot Sze'], 'Max. Lot Size': r['Max. Lot Size'],
            'Rounding val.': r['Rounding val.'],
            'Status': 'Review required' if not eligible else 'Candidate for approval',
            'Notes': '; '.join(flags),
        })
        charts[(mat, plant)] = pd.DataFrame({
            'Customer 601': streams['Customer'],
            'STO 641': streams['STO'], 'Selected demand': selected,
        })
    return pd.DataFrame(rows), charts, len(weeks), int(bad_quantity)


def make_excel(df, settings):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = 'Recommendations'
    ws.append(list(df.columns))
    for cell in ws[1]:
        cell.fill = PatternFill('solid', fgColor='134395')
        cell.font = Font(color='FFFFFF', bold=True)
        cell.alignment = Alignment(wrap_text=True)
    for values in df.itertuples(index=False, name=None):
        ws.append([None if pd.isna(v) else v for v in values])
    status_col = list(df.columns).index('Status') + 1
    for row in ws.iter_rows(min_row=2):
        if row[status_col - 1].value == 'Review required':
            row[status_col - 1].fill = PatternFill('solid', fgColor='FCE4D6')
    for i, name in enumerate(df.columns, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(42, max(13, len(name) + 2))
    ws.freeze_panes = 'C2'
    ws.auto_filter.ref = ws.dimensions
    notes = wb.create_sheet('Methodology')
    lines = [
        'Messer Safety Stock Recommendation Tool | Phase 1A/1B',
        f'Generated: {datetime.now():%Y-%m-%d %H:%M}',
        *[f'{key}: {value}' for key, value in settings.items()],
        'Only 601 and 641 included; 602/642 reversals are NOT available.',
        '601 and 641 are separate outbound signals; no aggregation across plants.',
        'Demand = gross outbound issues. Reversals may cause overstatement.',
        'Weekly zero-demand periods are included in the sample standard deviation.',
        'Statistical SS = Z * StdDev(weekly demand) * sqrt(lead time days / 7).',
        'Optional DoS floor = mean weekly demand / 7 * floor days.',
        'Lead time is treated as fixed; no lead-time variability modeled.',
        'Cycle service level is not equivalent to line-item fill rate.',
        'Strategy Group 40 eligible; 20 excluded; missing strategy requires review.',
        'Base stock unit must be confirmed; matching text alone does not prove conversion.',
        'No-demand and intermittent-demand items require manual review.',
        'Plant roles and replenishment paths require Supply Chain validation.',
        'No inventory pooling or network optimization is included yet.',
        'SAP changes require approval; recommendations are not automatically applied.',
    ]
    for line in lines:
        notes.append([line])
    notes.column_dimensions['A'].width = 115
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


with st.sidebar:
    st.header('Parameters')
    service = st.selectbox('Cycle service level', list(Z_SCORES), index=1)
    months = st.slider('Complete calendar months', 3, 36, 12)
    min_weeks = st.number_input('Minimum observation weeks', 4, 104, 26)
    min_active = st.number_input('Minimum weeks with demand', 1, 52, 8)
    lt_source = st.radio('Lead time', ['TRLT with PDT+GRT fallback', 'PDT+GRT'])
    dos_floor = st.checkbox('Enforce Days of Supply floor', value=False)
    dos_days = st.slider('DoS floor days', 5, 60, 15, 5, disabled=not dos_floor)
    delta_threshold = st.number_input('Alignment threshold (stock units)', 0, 100, 5)

left, right = st.columns(2)
with left:
    marc_file = st.file_uploader('MARC plant-material extract (.xlsx)', type='xlsx')
with right:
    mb51_file = st.file_uploader('MB51 601/641 extract (.xlsx)', type='xlsx')
if not (marc_file and mb51_file):
    st.info('Upload both SAP extracts. MB51 must contain Quantity, not Qty in unit of entry.')
    st.stop()

try:
    marc = load_xlsx(marc_file.getvalue())
    mb51 = load_xlsx(mb51_file.getvalue())
    require_columns(marc, ['Material', 'Plnt', 'Safety Stock'], 'MARC')
    require_columns(mb51, ['Material', 'Plant', 'Movement Type', 'Posting Date', 'Quantity'], 'MB51')
    st.subheader('Master-data mapping')
    optional = ['(not available)'] + list(marc.columns)
    strategy_col = st.selectbox('Strategy Group column (MARC-STRGR)', optional,
                                index=optional.index('Strategy Group') if 'Strategy Group' in optional else 0)
    unit_col = st.selectbox('MARC base unit column (not UoI unless confirmed)', optional,
                            index=optional.index('Base Unit') if 'Base Unit' in optional else 0)
    st.caption('Missing Strategy Group or base unit prevents automatic SS recommendations; demand analysis still runs.')
    st.subheader('Plant demand roles')
    st.caption('Mixed includes 601 and 641 at that plant. Confirm each role with Supply Chain.')
    plants = sorted(set(marc['Plnt'].map(material_key)) - {''})
    roles_df = pd.DataFrame({'Plant': plants, 'Role': ['Mixed'] * len(plants)})
    edited = st.data_editor(roles_df, hide_index=True, disabled=['Plant'],
                            column_config={'Role': st.column_config.SelectboxColumn('Role', options=ROLES, required=True)},
                            use_container_width=True)
    roles = dict(zip(edited['Plant'], edited['Role']))

    last_complete_month = pd.Timestamp.today().normalize().replace(day=1)
    default_date = (last_complete_month - pd.Timedelta(days=1)).date()
    selected_date = st.date_input('Last complete month (select any day in month)', default_date)
    end_month = pd.Timestamp(selected_date).replace(day=1) + pd.offsets.MonthBegin(1)
    if end_month > last_complete_month:
        raise ValueError('The selected month is not complete.')
    start_month = end_month - pd.DateOffset(months=months)
    # End exclusive, both boundaries Mondays, so all included weeks are complete.
    start = start_month + pd.Timedelta(days=(7 - start_month.weekday()) % 7)
    end = end_month - pd.Timedelta(days=end_month.weekday())
    if end <= start:
        raise ValueError('No complete weeks in the selected window.')
    st.caption(f'Analyzing complete weeks from {start:%Y-%m-%d} to {(end - pd.Timedelta(days=1)):%Y-%m-%d}.')
    result, charts, n_weeks, invalid_qty = calculate(
        marc, mb51, start, end, roles, Z_SCORES[service], min_weeks,
        min_active, lt_source, dos_floor, dos_days,
        None if strategy_col == '(not available)' else strategy_col,
        None if unit_col == '(not available)' else unit_col,
    )
    if invalid_qty:
        st.warning(f'{invalid_qty} MB51 rows had invalid quantities and were excluded.')
    st.warning('601/641 only: reversal movements were not extracted. Results represent gross outbound issues, not verified net demand.')
    eligible = result['Status'].eq('Candidate for approval')
    increase = int((result.loc[eligible, 'Delta'] > delta_threshold).sum())
    decrease = int((result.loc[eligible, 'Delta'] < -delta_threshold).sum())
    aligned = int(eligible.sum()) - increase - decrease
    st.subheader('Summary')
    for col, label, value in zip(st.columns(5),
                                 ['Material-plants', 'Increase candidates', 'Aligned', 'Decrease candidates', 'Review required'],
                                 [len(result), increase, aligned, decrease, int((~eligible).sum())]):
        col.metric(label, value)
    st.caption('Increase/decrease refers to the SAP safety-stock planning parameter, not physical stock on hand.')
    st.subheader('Recommendations')
    status_filter = st.multiselect('Filter by status', sorted(result['Status'].unique()))
    view = result[result['Status'].isin(status_filter)] if status_filter else result
    st.dataframe(view, use_container_width=True, hide_index=True, height=500)
    st.subheader('Material + plant drill-down')
    pairs = [(r['Material'], r['Plant']) for _, r in result.iterrows()]
    if pairs:
        pair = st.selectbox('Material | Plant', pairs, format_func=lambda p: f'{p[0]} | {p[1]}')
        st.bar_chart(charts[pair], height=290)
        st.dataframe(result.loc[(result['Material'] == pair[0]) & (result['Plant'] == pair[1])], hide_index=True)
    settings = {'Service': service, 'Months': months, 'Complete weeks': n_weeks,
                'Window start': start.date(), 'Window end': (end - pd.Timedelta(days=1)).date(),
                'Lead time source': lt_source, 'DoS floor': dos_floor, 'DoS days': dos_days}
    st.download_button('Download formatted Excel', make_excel(result, settings),
                       file_name=f'SS_Recommendations_{datetime.now():%Y%m%d}.xlsx',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
except (ValueError, KeyError, TypeError) as error:
    st.error(f'Unable to analyze the extracts: {error}')
