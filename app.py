"""Messer Spec Gas Network Inventory Optimization v3.2.
Run: pip install streamlit pandas numpy openpyxl
     streamlit run app_v3_2.py
Inputs: SAP MARC, MB51 (601/641), integrated sourcing/routing master.
Planning assumptions: MTS, units 1:1. No SAP changes are performed.
"""
import io
from collections import defaultdict, deque
from datetime import datetime
import numpy as np
import pandas as pd
import streamlit as st

Z = {'90%': 1.282, '95%': 1.645, '97.5%': 1.960, '99%': 2.326}
st.set_page_config(page_title='Messer | Network Inventory Optimization', page_icon='📦', layout='wide')
st.markdown('<style>h1,h2,h3{color:#134395}</style>', unsafe_allow_html=True)
st.title('Spec Gas Network Inventory Optimization')
st.caption('Version 3.3 | Branch inventory and filling-plant demand reconciliation | Decision support only')


def key(v):
    if pd.isna(v): return ''
    v = str(v).strip()
    if v.endswith('.0') and v[:-2].isdigit(): v = v[:-2]
    return (v.lstrip('0') or '0') if v.isdigit() else v


@st.cache_data(show_spinner=False)
def read_xlsx(blob, sheet=0):
    return pd.read_excel(io.BytesIO(blob), sheet_name=sheet, dtype=str, engine='openpyxl')


def validate(df, columns, label):
    missing = [c for c in columns if c not in df]
    if missing: raise ValueError(f'{label} missing: {missing}')


def demand_series(grouped, mat, plant, weeks):
    try: return grouped.loc[(mat, plant)].reindex(weeks, fill_value=0).astype(float)
    except KeyError: return pd.Series(0., index=weeks)


def delivery_gap(schedule):
    text = str(schedule or '').lower()
    if 'biweekly' in text: return 14, 'Biweekly; alternating week unverified'
    if any(s in text for s in ['as needed', 'as required', 'not specified', 'pending']):
        return np.nan, 'Conditional or unspecified schedule'
    if 'daily' in text: return 1, 'Daily approximation'
    days = sorted({i for i, token in enumerate(['mon','tue','wed','thu','fri','sat','sun']) if token in text})
    if not days: return np.nan, 'Unrecognized schedule'
    return max((days[(i+1) % len(days)] - day) % 7 or 7 for i, day in enumerate(days)), 'Maximum scheduled gap'


def graph_from_routes(routes):
    graph = defaultdict(list)
    for _, r in routes.iterrows():
        if str(r.get('Policy', 'Baseline')).strip() == 'Baseline':
            a, b = key(r['Origin Plant']), key(r['Destination Plant'])
            if a and b: graph[a].append((b, str(r.get('Delivery Schedule', '') or '')))
    return graph


def find_path(graph, source, destination):
    if source == destination: return [source], []
    queue = deque([(source, [source], [])]); seen = {source}
    while queue:
        node, path, schedules = queue.popleft()
        for nxt, schedule in graph.get(node, []):
            if nxt == destination: return path + [nxt], schedules + [schedule]
            if nxt not in seen:
                seen.add(nxt); queue.append((nxt, path + [nxt], schedules + [schedule]))
    return [], []


def export_workbook(tables, notes):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook(); wb.remove(wb.active)
    for title, frame in tables.items():
        ws = wb.create_sheet(title[:31]); ws.append(frame.columns.tolist())
        for cell in ws[1]:
            cell.fill = PatternFill('solid', fgColor='134395')
            cell.font = Font(bold=True, color='FFFFFF')
        for values in frame.itertuples(index=False, name=None):
            ws.append([None if pd.isna(v) else v for v in values])
        ws.freeze_panes = 'D2'; ws.auto_filter.ref = ws.dimensions
        for i, col in enumerate(frame.columns, 1):
            ws.column_dimensions[get_column_letter(i)].width = min(43, max(13, len(col)+2))
    ws = wb.create_sheet('Methodology'); ws.column_dimensions['A'].width = 115
    for text in notes: ws.append([text])
    output = io.BytesIO(); wb.save(output); return output.getvalue()


with st.sidebar:
    st.header('Parameters')
    service = st.selectbox('Cycle service level', list(Z), index=1)
    months = st.slider('Complete months of demand', 3, 36, 12)
    min_weeks = st.number_input('Minimum observation weeks', 4, 104, 26)
    min_active = st.number_input('Minimum active-demand weeks', 1, 52, 8)
    pilot_lt = st.number_input('Pilot branch transit/receipt lead time (calendar days)', 0., 60., 0., 1.,
        help='0 leaves branch order-up-to targets blank. Positive values are assumptions, not validated route lead times.')

c1, c2 = st.columns(2)
with c1: marc_file = st.file_uploader('MARC (.xlsx)', type='xlsx')
with c2: mb51_file = st.file_uploader('MB51 (.xlsx)', type='xlsx')
network_file = st.file_uploader('Integrated Sourcing & Routing Master (.xlsx)', type='xlsx')
if not all([marc_file, mb51_file, network_file]):
    st.info('Upload MARC, MB51, and the revised integrated sourcing/routing workbook.'); st.stop()

try:
    marc = read_xlsx(marc_file.getvalue())
    mb51 = read_xlsx(mb51_file.getvalue())
    net = network_file.getvalue()
    sourcing = read_xlsx(net, 'Integrated Master')
    routing = read_xlsx(net, 'Routing Legs')
    validate(marc, ['Material','Plnt','Safety Stock'], 'MARC')
    validate(mb51, ['Material','Plant','Movement Type','Posting Date','Quantity'], 'MB51')
    validate(sourcing, ['Material','Destination Plant','Sourcing Plant','Filling Plant'], 'Integrated Master')
    validate(routing, ['Origin Plant','Destination Plant','Delivery Schedule'], 'Routing Legs')
    for df, field in [(marc,'Plnt'),(mb51,'Plant'),(sourcing,'Destination Plant'),
                      (sourcing,'Sourcing Plant'),(sourcing,'Filling Plant'),
                      (routing,'Origin Plant'),(routing,'Destination Plant')]:
        df[field] = df[field].map(key)
    for df in (marc, mb51, sourcing): df['Material'] = df['Material'].map(key)
    if marc.duplicated(['Material','Plnt']).any(): raise ValueError('Duplicate MARC Material + Plnt rows')
    if sourcing.duplicated(['Material','Destination Plant']).any(): raise ValueError('Duplicate sourcing Material + Destination Plant rows')

    # Labels are independent of the selected demand window.
    material_names = {}
    if 'Material Description' in mb51:
        descriptions = mb51[['Material','Material Description']].dropna()
        descriptions = descriptions[descriptions['Material Description'].str.strip().ne('')]
        material_names = descriptions.drop_duplicates('Material').set_index('Material')['Material Description'].to_dict()
    filling_names = {}
    for _, row in sourcing.iterrows():
        plant, name = row['Filling Plant'], row.get('Filling Name','')
        if plant and pd.notna(name) and str(name).strip(): filling_names.setdefault(plant, str(name).strip())

    for c in ['Safety Stock','TRLT','PDT','GRT']:
        if c not in marc: marc[c] = 0
        marc[c] = pd.to_numeric(marc[c], errors='coerce').fillna(0)
    master = marc.set_index(['Material','Plnt'])
    mb51['Posting Date'] = pd.to_datetime(mb51['Posting Date'], errors='coerce')
    mb51['Movement Type'] = pd.to_numeric(mb51['Movement Type'], errors='coerce')
    mb51['Quantity'] = pd.to_numeric(mb51['Quantity'], errors='coerce')
    first_current_month = pd.Timestamp.today().normalize().replace(day=1)
    selected = st.date_input('Last complete demand month', (first_current_month-pd.Timedelta(days=1)).date())
    end_month = pd.Timestamp(selected).replace(day=1) + pd.offsets.MonthBegin(1)
    if end_month > first_current_month: raise ValueError('Select a completed month')
    start_month = end_month - pd.DateOffset(months=months)
    start = start_month + pd.Timedelta(days=(7-start_month.weekday())%7)
    end = end_month - pd.Timedelta(days=end_month.weekday())
    weeks = pd.date_range(start, end-pd.Timedelta(days=1), freq='W-MON')
    if len(weeks) < 2: raise ValueError('At least two complete weeks are required')
    mb51 = mb51.loc[mb51['Posting Date'].ge(start)&mb51['Posting Date'].lt(end)&mb51['Movement Type'].isin([601,641])].copy()
    invalid = int(mb51['Quantity'].isna().sum()); mb51 = mb51.dropna(subset=['Quantity'])
    mb51['Demand'] = mb51['Quantity'].abs()
    mb51['Week'] = mb51['Posting Date'].dt.to_period('W-SUN').dt.start_time
    sales = mb51.loc[mb51['Movement Type']==601].groupby(['Material','Plant','Week'])['Demand'].sum()
    transfers = mb51.loc[mb51['Movement Type']==641].groupby(['Material','Plant','Week'])['Demand'].sum()
    graph = graph_from_routes(routing)
    branch_rows = []; pooled = defaultdict(lambda:pd.Series(0., index=weeks)); members = defaultdict(set)
    for _, row in sourcing.iterrows():
        mat, dest, src, fill = [row[k] for k in ['Material','Destination Plant','Sourcing Plant','Filling Plant']]
        customer = demand_series(sales, mat, dest, weeks)
        sto = demand_series(transfers, mat, dest, weeks)
        if dest.startswith('2') and fill:
            pooled[(mat,fill)] = pooled[(mat,fill)] + customer
            members[(mat,fill)].add(dest)
        if not dest.startswith('2'): continue
        path, schedules = find_path(graph, src, dest)
        last_schedule = schedules[-1] if schedules else ''
        gap, gap_note = delivery_gap(last_schedule)
        avg = float(customer.mean()); sd = float(customer.std(ddof=1)); active = int((customer>0).sum())
        current = float(master.loc[(mat,dest),'Safety Stock']) if (mat,dest) in master.index else np.nan
        lt = float(pilot_lt) if pilot_lt>0 else np.nan
        coverage = np.ceil(avg*gap/7) if pd.notna(gap) else np.nan
        protection = gap+lt if pd.notna(gap) and pd.notna(lt) else np.nan
        ss = np.ceil(Z[service]*sd*np.sqrt(protection/7)) if pd.notna(protection) else np.nan
        target = np.ceil(avg*protection/7+ss) if pd.notna(ss) else np.nan
        flags = []
        if not path: flags.append('Route missing')
        if pd.isna(gap): flags.append('Frequency missing')
        if pd.isna(lt): flags.append('Transit/receipt LT unknown')
        if active<min_active: flags.append('Intermittent demand')
        if len(weeks)<min_weeks: flags.append('Short history')
        branch_rows.append({'Material':mat,'Material Name':material_names.get(mat,''),
            'Plant':dest,'Branch Name':row.get('Destination Name',''),
            'Sourcing Plant':src,'Filling Plant':fill,'Filling Plant Name':filling_names.get(fill,''),
            'Route':' > '.join(path),'Final Delivery Schedule':last_schedule,'Max Delivery Gap Days':gap,
            'Customer 601 Qty':round(float(customer.sum()),1),'STO 641 Qty':round(float(sto.sum()),1),
            'Avg Weekly Customer Demand':round(avg,2),'Std Dev Weekly':round(sd,2),
            'Active Weeks':active,'Delivery Cycle Coverage Units':coverage,'Modeled Branch SS':ss,
            'Order-up-to Inventory Position':target,'Current MARC SS':current,
            'Status':'Review required' if flags else 'Pilot estimate only','Exceptions':'; '.join(flags)})
    branch = pd.DataFrame(branch_rows)
    filling_rows = []
    keys = set(pooled)
    keys.update((mat,plant) for mat,plant in marc[['Material','Plnt']].itertuples(index=False,name=None) if plant.startswith('1'))
    for mat,fill in sorted(keys):
        down = pooled.get((mat,fill), pd.Series(0., index=weeks))
        direct = demand_series(sales, mat, fill, weeks)
        sto = demand_series(transfers, mat, fill, weeks)
        outbound = direct+sto
        avg = float(outbound.mean()); sd = float(outbound.std(ddof=1)); active = int((outbound>0).sum())
        down_sd = float(down.std(ddof=1))
        mr = master.loc[(mat,fill)] if (mat,fill) in master.index else None
        lt = float(mr['TRLT'] if mr['TRLT']>0 else mr['PDT']+mr['GRT']) if mr is not None else np.nan
        current = float(mr['Safety Stock']) if mr is not None else np.nan
        eligible = pd.notna(lt) and lt>0 and len(weeks)>=min_weeks
        operational_ss = int(np.ceil(Z[service]*sd*np.sqrt(lt/7))) if eligible and active>=min_active else np.nan
        network_ss = int(np.ceil(Z[service]*down_sd*np.sqrt(lt/7))) if eligible and (down>0).sum()>=min_active else np.nan
        flags=[]
        if not eligible: flags.append('Lead time or observation period insufficient')
        if active<min_active: flags.append('Low outbound demand frequency')
        if sto.sum()>down.sum(): flags.append('Outbound STO exceeds attributed downstream 601: investigate coverage, timing, batching')
        filling_rows.append({'Material':mat,'Material Name':material_names.get(mat,''),
            'Filling Plant':fill,'Filling Plant Name':filling_names.get(fill,''),
            'Downstream Branches Supported':len(members.get((mat,fill),set())),
            'Direct Customer Shipments (601)':round(float(direct.sum()),1),
            'Interplant Shipments (641)':round(float(sto.sum()),1),
            'Actual Outbound Qty (601+641)':round(float(outbound.sum()),1),
            'Network-attributed Downstream 601':round(float(down.sum()),1),
            'Outbound minus Attributed':round(float(outbound.sum()-down.sum()),1),
            'Avg Weekly Outbound':round(avg,2),'Std Dev Weekly Outbound':round(sd,2),
            'Active Outbound Weeks':active,'Production LT Days':lt,
            'Operational SS (Outbound)':operational_ss,'Network SS Scenario (601)':network_ss,
            'Current MARC SS':current,'Status':'Scenario for review','Notes':'; '.join(flags)})
    filling = pd.DataFrame(filling_rows)
    st.subheader('Network coverage')
    for col,label,value in zip(st.columns(4),['Branch material-plants','Routes mapped','Branch targets calculated','Filling material-pools'],
        [len(branch),int(branch['Route'].ne('').sum()),int(branch['Order-up-to Inventory Position'].notna().sum()),len(filling)]):
        col.metric(label,value)
    st.caption(f'Complete-week demand window: {start:%Y-%m-%d} to {(end-pd.Timedelta(days=1)):%Y-%m-%d}. Invalid quantities excluded: {invalid}.')
    st.warning('Filling operational demand = local 601 + 641. Network-attributed downstream 601 is a separate scenario, not additional demand. MB51 reversals are excluded.')
    t1,t2,t3=st.tabs(['Branch Inventory','Filling Plant Inventory','Exceptions'])
    with t1: st.dataframe(branch,hide_index=True,use_container_width=True,height=540)
    drilldown_df = pd.DataFrame()
    weekly_drilldown_df = pd.DataFrame()
    with t2:
        st.dataframe(filling, hide_index=True, use_container_width=True, height=500)
        st.divider()
        st.subheader('Demand Reconciliation Drill-Down')
        st.caption('Shows the exact downstream branches used for the selected filling plant and material. Zero-demand branches remain visible.')
        materials = sorted(filling['Material'].dropna().unique())
        selected_material = st.selectbox('Material', materials,
            format_func=lambda v: f"{v} | {material_names.get(v, '')}", key='drill_material')
        fill_choices = sorted(filling.loc[filling['Material'].eq(selected_material), 'Filling Plant'].dropna().unique())
        selected_fill = st.selectbox('Filling plant', fill_choices,
            format_func=lambda v: f"{v} | {filling_names.get(v, '')}", key='drill_fill')
        matched = sourcing.loc[
            sourcing['Material'].eq(selected_material)
            & sourcing['Filling Plant'].eq(selected_fill)
            & sourcing['Destination Plant'].str.startswith('2', na=False)
        ].drop_duplicates(['Material', 'Destination Plant'])
        details = []
        weekly = []
        for _, assignment in matched.iterrows():
            plant = assignment['Destination Plant']
            customer = demand_series(sales, selected_material, plant, weeks)
            sto = demand_series(transfers, selected_material, plant, weeks)
            details.append({'Material': selected_material,
                'Material Name': material_names.get(selected_material, ''),
                'Filling Plant': selected_fill,
                'Filling Plant Name': filling_names.get(selected_fill, ''),
                'Plant': plant, 'Branch Name': assignment.get('Destination Name', ''),
                'Customer 601': float(customer.sum()), 'STO 641': float(sto.sum()),
                'Active 601 Weeks': int((customer > 0).sum())})
            weekly.extend({'Week': week, 'Plant': plant,
                'Branch Name': assignment.get('Destination Name', ''),
                'Customer 601': float(qty)} for week, qty in customer.items())
        drilldown_df = pd.DataFrame(details, columns=[
            'Material', 'Material Name', 'Filling Plant', 'Filling Plant Name',
            'Plant', 'Branch Name', 'Customer 601', 'STO 641', 'Active 601 Weeks'])
        weekly_drilldown_df = pd.DataFrame(weekly, columns=['Week', 'Plant', 'Branch Name', 'Customer 601'])
        if not drilldown_df.empty:
            drilldown_df = drilldown_df.sort_values('Customer 601', ascending=False)
        st.dataframe(drilldown_df, hide_index=True, use_container_width=True, height=400)
        calculated = float(drilldown_df['Customer 601'].sum())
        modeled_row = filling.loc[filling['Material'].eq(selected_material)
            & filling['Filling Plant'].eq(selected_fill)].iloc[0]
        modeled = float(modeled_row['Network-attributed Downstream 601'])
        c1, c2, c3, c4 = st.columns(4)
        c1.metric('Branches supported', len(drilldown_df))
        c2.metric('Calculated downstream 601', f'{calculated:,.0f}')
        c3.metric('Modeled downstream 601', f'{modeled:,.0f}')
        c4.metric('Reconciliation difference', f'{calculated - modeled:,.0f}')
        if abs(calculated - modeled) < 0.01:
            st.success('The branch-level customer 601 quantities reconcile to the modeled downstream total.')
        else:
            st.error('Downstream total does not reconcile. Check duplicate assignments and observation-window settings.')
        st.caption('This reconciles the modeled downstream 601 calculation, not filling-plant 641 shipments. STO timing, intermediate inventory and incomplete scope can create differences.')
        st.subheader('Weekly downstream customer demand')
        if not weekly_drilldown_df.empty:
            chart = weekly_drilldown_df.pivot_table(index='Week', columns='Branch Name',
                values='Customer 601', aggfunc='sum', fill_value=0)
            selected_branches = st.multiselect('Branches to display', list(chart.columns),
                default=list(chart.columns[:min(5, len(chart.columns))]), key='drill_branches')
            if selected_branches:
                st.line_chart(chart[selected_branches], height=300)
            st.caption('Choose branches to compare their weekly demand. The underlying weekly records are included in the Excel export.')

    with t3: st.dataframe(branch.loc[branch['Exceptions'].ne('')],hide_index=True,use_container_width=True,height=480)
    notes=[f'Generated: {datetime.now():%Y-%m-%d %H:%M}',f'Window: {start.date()} to {(end-pd.Timedelta(days=1)).date()}',
        f'Cycle service level: {service}','All uploaded materials assumed MTS; quantity conversion assumed 1:1.',
        'Filling operational demand is local 601 + 641; downstream 601 is a separate network scenario.',
        'Branches supported is the count of distinct branches mapped to a filling origin for a material, not necessarily active receiving branches.',
        'Gross goods issues are used; reversals 602/642 were not supplied.',
        'Statistical SS = Z * standard deviation of weekly demand * sqrt(lead time days / 7).',
        'Branch target requires transit/receipt LT; pilot LT is an assumption, not a verified route measurement.',
        'Do not compare branch inventory-position targets directly with MARC safety stock.',
        'Results require Supply Chain review before any SAP master-data changes.']
    st.download_button('Download analysis Excel',export_workbook({'Branch Inventory':branch,'Filling Plant':filling,
        'Branch Exceptions':branch.loc[branch['Exceptions'].ne('')],
        'Selected Branch Drilldown':drilldown_df,
        'Selected Weekly Demand':weekly_drilldown_df},notes),
        file_name=f'SpecGas_Network_Inventory_V3_3_{datetime.now():%Y%m%d}.xlsx',
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
except (ValueError,KeyError,TypeError,IndexError) as exc:
    st.error(f'Unable to analyze the extracts: {exc}')
