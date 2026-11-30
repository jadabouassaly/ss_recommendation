"""Messer Spec Gas Network Inventory Optimization v4.0.
Run: pip install streamlit pandas numpy openpyxl
     streamlit run app_v4.py
Inputs: MARC, MB51, Integrated Sourcing & Routing Master.
Simulation only: no SAP updates. All materials MTS, units 1:1.
"""
import io
import math
from collections import defaultdict, deque
from datetime import datetime
import numpy as np
import pandas as pd
import streamlit as st

Z = {'90%': 1.282, '95%': 1.645, '97.5%': 1.96, '99%': 2.326}
st.set_page_config(page_title='Messer | Network Inventory Optimization', page_icon='📦', layout='wide')
st.markdown('<style>h1,h2,h3{color:#134395}</style>', unsafe_allow_html=True)
st.title('Spec Gas Network Inventory Optimization')
st.caption('Version 4.0 | MRP parameter scenarios, branch coverage, filling-plant demand reconciliation')


def key(v):
    if pd.isna(v): return ''
    t = str(v).strip()
    if t.endswith('.0') and t[:-2].isdigit(): t = t[:-2]
    return (t.lstrip('0') or '0') if t.isdigit() else t


@st.cache_data(show_spinner=False)
def load(blob, sheet=0):
    return pd.read_excel(io.BytesIO(blob), sheet_name=sheet, dtype=str, engine='openpyxl')


def num(v):
    try:
        n = float(v)
        return n if np.isfinite(n) else np.nan
    except (ValueError, TypeError): return np.nan


def present(v):
    return pd.notna(num(v)) and num(v) > 0


def normalize_lot(code):
    code = str(code).strip().upper() if pd.notna(code) else ''
    return code if code in ('EX','FX','HB') else ''


def scenario_value(sap, default, override, mode, is_text=False):
    if is_text:
        original = str(sap).strip().upper() if pd.notna(sap) else ''
        valid = bool(original)
    else:
        original = num(sap)
        valid = pd.notna(original) and original > 0
    if mode == 'Override All': return override, 'Override'
    if valid: return original, 'SAP'
    if mode == 'Hybrid': return default, 'Default'
    return np.nan if not is_text else '', 'Missing SAP'


def planning_params(row, mode, config, overrides):
    material, plant = row['Material'], row['Plnt']
    change = overrides.get((material,plant), {})
    specs = [
        ('MRP Type','Typ',config['mrp'],True),
        ('Lot Procedure','LS',config['lot'],True),
        ('Quantity Increment','Rounding val.',config['increment'],False),
        ('Minimum Lot','Min. Lot Sze',config['minimum'],False),
        ('Maximum Lot','Max. Lot Size',config['maximum'],False),
        ('Fixed Lot','Fix. lot size',config['fixed'],False),
    ]
    output = {'Material':material,'Plant':plant}
    for name,field,default,is_text in specs:
        original = row.get(field,'')
        # A zero for maximum/fixed means no restriction; do not treat it as a mandatory lot.
        value, source = scenario_value(original, default, config['overrides'][name], mode, is_text)
        if name in change and pd.notna(change[name]) and str(change[name]).strip():
            value = change[name]; source = 'Material/Plant Override'
        if not is_text: value = num(value)
        else: value = str(value).strip().upper()
        output[f'SAP {name}'] = original if pd.notna(original) else ''
        output[f'Scenario {name}'] = value
        output[f'{name} Source'] = source
    return output


def lot_proposal(shortage, proc, minimum, maximum, fixed, increment):
    """Illustrative replenishment quantity, not a full SAP MRP run."""
    if pd.isna(shortage) or shortage <= 0: return 0, 'No shortage'
    if not present(increment): return np.nan, 'Missing/invalid increment'
    increment = float(increment)
    if proc == 'EX': quantity = max(shortage,minimum if present(minimum) else 0)
    elif proc == 'FX':
        if not present(fixed): return np.nan,'FX requires fixed lot size'
        quantity = math.ceil(shortage/float(fixed))*float(fixed)
    elif proc == 'HB': return np.nan,'HB requires maximum-stock planning, not modeled'
    else: return np.nan,'Lot procedure unsupported or missing'
    quantity = math.ceil(quantity/increment)*increment
    if present(maximum) and quantity > maximum:
        return quantity,'Above maximum lot: split orders required; review'
    return quantity,'Illustrative quantity; MRP dates and receipts not modeled'


def series(group,mat,plant,weeks):
    try:return group.loc[(mat,plant)].reindex(weeks,fill_value=0).astype(float)
    except KeyError:return pd.Series(0.,index=weeks)


def route_graph(df):
    graph=defaultdict(list)
    for _,r in df.iterrows():
        if str(r.get('Policy','Baseline')).strip()=='Baseline':
            a,b=key(r['Origin Plant']),key(r['Destination Plant'])
            if a and b:graph[a].append((b,str(r.get('Delivery Schedule','') or '')))
    return graph


def route_path(graph,src,dst):
    if src==dst:return [src],[]
    q=deque([(src,[src],[])]);seen={src}
    while q:
        node,path,days=q.popleft()
        for nxt,schedule in graph.get(node,[]):
            if nxt==dst:return path+[nxt],days+[schedule]
            if nxt not in seen:seen.add(nxt);q.append((nxt,path+[nxt],days+[schedule]))
    return [],[]


def max_gap(text):
    t=str(text or '').lower()
    if 'biweekly' in t:return 14
    if any(v in t for v in ['as needed','as required','not specified','pending']):return np.nan
    if 'daily' in t:return 1
    days=sorted({i for i,v in enumerate(['mon','tue','wed','thu','fri','sat','sun']) if v in t})
    return max((days[(i+1)%len(days)]-v)%7 or 7 for i,v in enumerate(days)) if days else np.nan


def excel_export(sheets, notes):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb=Workbook();wb.remove(wb.active)
    for title,df in sheets.items():
        ws=wb.create_sheet(title[:31]);ws.append(list(df.columns))
        for cell in ws[1]:cell.fill=PatternFill('solid',fgColor='134395');cell.font=Font(color='FFFFFF',bold=True)
        for values in df.itertuples(index=False,name=None):
            ws.append([None if pd.isna(v) else v for v in values])
        ws.freeze_panes='D2';ws.auto_filter.ref=ws.dimensions
        for i,c in enumerate(df.columns,1):ws.column_dimensions[get_column_letter(i)].width=min(44,max(13,len(c)+2))
    note=wb.create_sheet('Methodology');note.column_dimensions['A'].width=115
    for text in notes:note.append([text])
    out=io.BytesIO();wb.save(out);return out.getvalue()


with st.sidebar:
    st.header('Demand and inventory')
    service=st.selectbox('Cycle service level',list(Z),index=1)
    months=st.slider('Complete months of demand',3,36,12)
    min_weeks=st.number_input('Minimum observation weeks',4,104,26)
    min_active=st.number_input('Minimum active-demand weeks',1,52,8)
    branch_lt=st.number_input('Pilot branch transit/receipt LT (days)',0.,60.,0.,1.,help='0 leaves order-up-to target blank')
    st.divider()
    st.header('MRP planning parameters')
    mode=st.radio('Planning Parameter Mode',['Hybrid','SAP Values','Override All'],index=0)
    mrp=st.selectbox('Default / override MRP Type',['PD','VB','VM'],index=0)
    lot=st.selectbox('Default / override Lot Procedure',['EX','FX','HB'],index=0)
    increment=st.number_input('Default / override quantity increment',min_value=1.,value=1.,step=1.)
    minimum=st.number_input('Default / override minimum lot',min_value=0.,value=1.,step=1.)
    maximum=st.number_input('Default / override maximum lot (0 = unrestricted)',min_value=0.,value=0.,step=1.)
    fixed=st.number_input('Default / override fixed lot (0 = unset)',min_value=0.,value=0.,step=1.)
    config={'mrp':mrp,'lot':lot,'increment':increment,'minimum':minimum,'maximum':maximum,'fixed':fixed,
            'overrides':{'MRP Type':mrp,'Lot Procedure':lot,'Quantity Increment':increment,
                         'Minimum Lot':minimum,'Maximum Lot':maximum,'Fixed Lot':fixed}}
    st.caption('Hybrid uses maintained SAP values first, then defaults. Override All applies sidebar values. Material/Plant overrides take precedence.')

c1,c2=st.columns(2)
with c1:mf=st.file_uploader('MARC extract (.xlsx)',type='xlsx')
with c2:bf=st.file_uploader('MB51 extract (.xlsx)',type='xlsx')
nf=st.file_uploader('Integrated Sourcing & Routing Master (.xlsx)',type='xlsx')
if not all([mf,bf,nf]):
    st.info('Upload MARC, MB51, and the revised integrated sourcing/routing master.');st.stop()

try:
    m=load(mf.getvalue());b=load(bf.getvalue());blob=nf.getvalue()
    sourcing=load(blob,'Integrated Master');routing=load(blob,'Routing Legs')
    for label,df,required in [('MARC',m,['Material','Plnt','Safety Stock']),
        ('MB51',b,['Material','Plant','Movement Type','Posting Date','Quantity']),
        ('Integrated Master',sourcing,['Material','Destination Plant','Sourcing Plant','Filling Plant']),
        ('Routing Legs',routing,['Origin Plant','Destination Plant','Delivery Schedule'])]:
        missing=[x for x in required if x not in df]
        if missing:raise ValueError(f'{label} missing {missing}')
    for df,col in [(m,'Plnt'),(b,'Plant'),(sourcing,'Destination Plant'),(sourcing,'Sourcing Plant'),
                   (sourcing,'Filling Plant'),(routing,'Origin Plant'),(routing,'Destination Plant')]:df[col]=df[col].map(key)
    for df in (m,b,sourcing):df['Material']=df['Material'].map(key)
    if m.duplicated(['Material','Plnt']).any():raise ValueError('MARC duplicate Material+Plnt rows')
    if sourcing.duplicated(['Material','Destination Plant']).any():raise ValueError('Sourcing duplicate Material+Destination Plant rows')
    for col in ['Typ','LS','Fix. lot size','Min. Lot Sze','Max. Lot Size','Rounding val.','TRLT','PDT','GRT']:
        if col not in m:m[col]=''
    for col in ['Safety Stock','TRLT','PDT','GRT']:
        m[col]=pd.to_numeric(m[col],errors='coerce').fillna(0)
    names={}
    if 'Material Description' in b:
        d=b[['Material','Material Description']].dropna()
        d=d[d['Material Description'].str.strip().ne('')]
        names=d.drop_duplicates('Material').set_index('Material')['Material Description'].to_dict()
    fill_names={}
    for _,r in sourcing.iterrows():
        name=r.get('Filling Name','')
        if r['Filling Plant'] and pd.notna(name) and str(name).strip():fill_names.setdefault(r['Filling Plant'],str(name).strip())
    m_index=m.set_index(['Material','Plnt'])
    st.subheader('Material/Plant overrides (optional)')
    st.caption('Only enter rows requiring exceptions. Blank fields use the selected planning mode.')
    template=pd.DataFrame(columns=['Material','Plant','MRP Type','Lot Procedure','Quantity Increment','Minimum Lot','Maximum Lot','Fixed Lot'])
    override_table=st.data_editor(template,num_rows='dynamic',hide_index=True,use_container_width=True)
    overrides={}
    for _,r in override_table.iterrows():
        mat,plant=key(r.get('Material')),key(r.get('Plant'))
        if mat and plant:overrides[(mat,plant)]={k:r[k] for k in template.columns[2:] if pd.notna(r.get(k)) and str(r[k]).strip()}
    params=[]
    for _,r in m.iterrows():
        p=planning_params(r,mode,config,overrides)
        p['Material Name']=names.get(r['Material'],'')
        p['Current MARC SS']=float(r['Safety Stock'])
        params.append(p)
    param_df=pd.DataFrame(params)
    st.subheader('MRP planning scenario')
    st.dataframe(param_df,use_container_width=True,hide_index=True,height=380)
    first=pd.Timestamp.today().normalize().replace(day=1)
    selected=st.date_input('Last complete demand month',(first-pd.Timedelta(days=1)).date())
    end_month=pd.Timestamp(selected).replace(day=1)+pd.offsets.MonthBegin(1)
    if end_month>first:raise ValueError('Selected month is incomplete')
    start_month=end_month-pd.DateOffset(months=months)
    start=start_month+pd.Timedelta(days=(7-start_month.weekday())%7)
    end=end_month-pd.Timedelta(days=end_month.weekday())
    weeks=pd.date_range(start,end-pd.Timedelta(days=1),freq='W-MON')
    if len(weeks)<2:raise ValueError('No complete weeks')
    b['Posting Date']=pd.to_datetime(b['Posting Date'],errors='coerce')
    b['Movement Type']=pd.to_numeric(b['Movement Type'],errors='coerce')
    b['Quantity']=pd.to_numeric(b['Quantity'],errors='coerce')
    b=b.loc[b['Posting Date'].ge(start)&b['Posting Date'].lt(end)&b['Movement Type'].isin([601,641])].dropna(subset=['Quantity']).copy()
    b['Demand']=b['Quantity'].abs();b['Week']=b['Posting Date'].dt.to_period('W-SUN').dt.start_time
    sales=b.loc[b['Movement Type'].eq(601)].groupby(['Material','Plant','Week'])['Demand'].sum()
    sto=b.loc[b['Movement Type'].eq(641)].groupby(['Material','Plant','Week'])['Demand'].sum()
    graph=route_graph(routing)
    pooled=defaultdict(lambda:pd.Series(0.,index=weeks));members=defaultdict(set)
    branches=[]
    for _,r in sourcing.iterrows():
        mat,dest,source,fill=[r[c] for c in ['Material','Destination Plant','Sourcing Plant','Filling Plant']]
        customer=series(sales,mat,dest,weeks);trans=series(sto,mat,dest,weeks)
        if dest.startswith('2') and fill:
            pooled[(mat,fill)]=pooled[(mat,fill)]+customer;members[(mat,fill)].add(dest)
        if not dest.startswith('2'):continue
        path,schedules=route_path(graph,source,dest)
        gap=max_gap(schedules[-1]) if schedules else np.nan
        avg=float(customer.mean());sd=float(customer.std(ddof=1))
        protection=gap+branch_lt if pd.notna(gap) and branch_lt>0 else np.nan
        ss=math.ceil(Z[service]*sd*math.sqrt(protection/7)) if pd.notna(protection) else np.nan
        target=math.ceil(avg*protection/7+ss) if pd.notna(ss) else np.nan
        branches.append({'Material':mat,'Material Name':names.get(mat,''),'Plant':dest,
            'Branch Name':r.get('Destination Name',''),'Filling Plant':fill,'Filling Plant Name':fill_names.get(fill,''),
            'Sourcing Plant':source,'Route':' > '.join(path),'Delivery Schedule':schedules[-1] if schedules else '',
            'Maximum Delivery Gap Days':gap,'Customer 601 Qty':float(customer.sum()),'STO 641 Qty':float(trans.sum()),
            'Avg Weekly Customer Demand':round(avg,2),'Delivery Cycle Coverage':math.ceil(avg*gap/7) if pd.notna(gap) else np.nan,
            'Modeled Branch SS':ss,'Order-up-to Inventory Position':target,
            'Current MARC SS':float(m_index.loc[(mat,dest),'Safety Stock']) if (mat,dest) in m_index.index else np.nan,
            'Status':'Pilot; validate LT and MRP policy' if pd.notna(target) else 'Review route / lead time'})
    branch_df=pd.DataFrame(branches)
    p_lookup=param_df.set_index(['Material','Plant'])
    filling=[]
    fill_keys=set(pooled)|{(mat,plant) for mat,plant in m[['Material','Plnt']].itertuples(index=False,name=None) if plant.startswith('1')}
    for mat,fill in sorted(fill_keys):
        direct=series(sales,mat,fill,weeks);trans=series(sto,mat,fill,weeks)
        outbound=direct+trans;down=pooled.get((mat,fill),pd.Series(0.,index=weeks))
        mr=m_index.loc[(mat,fill)] if (mat,fill) in m_index.index else None
        lt=float(mr['TRLT'] if mr['TRLT']>0 else mr['PDT']+mr['GRT']) if mr is not None else np.nan
        avg=float(outbound.mean());sd=float(outbound.std(ddof=1))
        valid=pd.notna(lt) and lt>0 and len(weeks)>=min_weeks and (outbound>0).sum()>=min_active
        ss=math.ceil(Z[service]*sd*math.sqrt(lt/7)) if valid else np.nan
        net_ss=math.ceil(Z[service]*float(down.std(ddof=1))*math.sqrt(lt/7)) if pd.notna(lt) and lt>0 and (down>0).sum()>=min_active and len(weeks)>=min_weeks else np.nan
        demand_during_lt=avg*lt/7 if pd.notna(lt) else np.nan
        indicative_rop=math.ceil(demand_during_lt+ss) if pd.notna(ss) else np.nan
        p=p_lookup.loc[(mat,fill)] if (mat,fill) in p_lookup.index else None
        proc=p['Scenario Lot Procedure'] if p is not None else ''
        increment=p['Scenario Quantity Increment'] if p is not None else np.nan
        minimum=p['Scenario Minimum Lot'] if p is not None else np.nan
        maximum=p['Scenario Maximum Lot'] if p is not None else np.nan
        fixed=p['Scenario Fixed Lot'] if p is not None else np.nan
        # Hypothetical shortage equal to one average week, not a genuine MRP proposal.
        proposed,lot_note=lot_proposal(avg,proc,minimum,maximum,fixed,increment)
        filling.append({'Material':mat,'Material Name':names.get(mat,''),'Filling Plant':fill,
            'Filling Plant Name':fill_names.get(fill,''),'Downstream Branches Supported':len(members.get((mat,fill),set())),
            'Direct Customer Shipments (601)':float(direct.sum()),'Interplant Shipments (641)':float(trans.sum()),
            'Actual Outbound Qty (601+641)':float(outbound.sum()),
            'Network-attributed Downstream 601':float(down.sum()),
            'Outbound minus Attributed':float(outbound.sum()-down.sum()),
            'Avg Weekly Outbound':round(avg,2),'Std Dev Weekly Outbound':round(sd,2),
            'Production LT Days':lt,'Operational SS (Outbound)':ss,'Network SS Scenario (601)':net_ss,
            'Expected Demand During LT':round(demand_during_lt,1) if pd.notna(demand_during_lt) else np.nan,
            'Illustrative Reorder Point':indicative_rop,'Current MARC SS':float(mr['Safety Stock']) if mr is not None else np.nan,
            'Scenario MRP Type':p['Scenario MRP Type'] if p is not None else '',
            'Scenario Lot Procedure':proc,'Scenario Quantity Increment':increment,
            'Illustrative One-week Lot Quantity':proposed,'Lot Note':lot_note,
            'Status':'Review required: simulation only'})
    fill_df=pd.DataFrame(filling)
    st.subheader('Network coverage')
    for col,label,value in zip(st.columns(4),['Branch material-plants','Routes mapped','Branch targets calculated','Filling material-pools'],
        [len(branch_df),int(branch_df['Route'].ne('').sum()),int(branch_df['Order-up-to Inventory Position'].notna().sum()),len(fill_df)]):col.metric(label,value)
    st.warning('MRP Type PD is a scenario parameter, not a claim that SAP currently runs PD. The lot quantity example is NOT an MRP run or production order. Gross 601/641 excludes reversals.')
    t1,t2,t3,t4=st.tabs(['Branch Inventory','Filling Plant Inventory','Demand Drill-Down','MRP Scenario'])
    with t1:st.dataframe(branch_df,hide_index=True,use_container_width=True,height=500)
    with t2:st.dataframe(fill_df,hide_index=True,use_container_width=True,height=500)
    drill=pd.DataFrame();weekly=pd.DataFrame()
    with t3:
        material=st.selectbox('Material',sorted(fill_df['Material'].unique()),format_func=lambda x:f"{x} | {names.get(x,'')}")
        fills=sorted(fill_df.loc[fill_df['Material'].eq(material),'Filling Plant'].unique())
        fill=st.selectbox('Filling plant',fills,format_func=lambda x:f"{x} | {fill_names.get(x,'')}")
        matched=sourcing.loc[sourcing['Material'].eq(material)&sourcing['Filling Plant'].eq(fill)&sourcing['Destination Plant'].str.startswith('2',na=False)]
        records=[];weekly_records=[]
        for _,r in matched.iterrows():
            dest=r['Destination Plant'];customer=series(sales,material,dest,weeks);transfer=series(sto,material,dest,weeks)
            records.append({'Plant':dest,'Branch Name':r.get('Destination Name',''),
                'Customer 601':float(customer.sum()),'STO 641':float(transfer.sum()),'Active Weeks':int((customer>0).sum())})
            weekly_records.extend({'Week':w,'Plant':dest,'Branch Name':r.get('Destination Name',''),
                'Customer 601':float(q)} for w,q in customer.items())
        drill=pd.DataFrame(records,columns=['Plant','Branch Name','Customer 601','STO 641','Active Weeks'])
        weekly=pd.DataFrame(weekly_records,columns=['Week','Plant','Branch Name','Customer 601'])
        if not drill.empty:drill=drill.sort_values('Customer 601',ascending=False)
        st.dataframe(drill,hide_index=True,use_container_width=True,height=350)
        actual=float(drill['Customer 601'].sum());expected=float(fill_df.loc[fill_df['Material'].eq(material)&fill_df['Filling Plant'].eq(fill),'Network-attributed Downstream 601'].iloc[0])
        c1,c2,c3=st.columns(3)
        c1.metric('Calculated downstream 601',f'{actual:,.0f}')
        c2.metric('Modeled downstream 601',f'{expected:,.0f}')
        c3.metric('Difference',f'{actual-expected:,.0f}')
        if abs(actual-expected)<0.01:st.success('Downstream 601 reconciles.')
        else:st.error('Downstream 601 mismatch; investigate assignments.')
        if not weekly.empty:
            chart=weekly.pivot_table(index='Week',columns='Plant',values='Customer 601',aggfunc='sum',fill_value=0)
            chosen=st.multiselect('Branch demand series',list(chart.columns),default=list(chart.columns[:min(5,len(chart.columns))]))
            if chosen:st.line_chart(chart[chosen],height=280)
    with t4:
        st.dataframe(param_df,hide_index=True,use_container_width=True,height=500)
        st.caption('Current SAP versus scenario parameters and source (SAP, Default, Override, Material/Plant Override).')
    notes=[f'Generated {datetime.now():%Y-%m-%d %H:%M}',f'Planning mode {mode}',f'Default MRP Type {mrp}',f'Default Lot Procedure {lot}',
        f'Demand window {start.date()} to {(end-pd.Timedelta(days=1)).date()}',
        'All materials MTS and quantities 1:1; MB51 601/641 gross outbound movements only.',
        'Hybrid = maintained SAP value then default. SAP Values = missing fields left blank. Override All = sidebar values.',
        'Material+Plant overrides take precedence in all modes.',
        'Blank lot quantity is treated as increment 1 only in Hybrid mode, not a fixed production lot of 1.',
        'EX means lot-for-lot; FX means fixed lot; HB is flagged for review, not simulated.',
        'One-week lot example is not an actual SAP MRP planned order; projected receipts, inventory and dates are unavailable.',
        'Operational filling SS uses local 601+641 weekly variability; downstream 601 is a separate network scenario.',
        'Branch order-up-to targets require validated transit and order review policy; pilot LT is an assumption.',
        'No SAP master-data updates are performed.']
    st.download_button('Download V4 analysis Excel',excel_export({'Branch Inventory':branch_df,'Filling Plant':fill_df,
        'MRP Parameters':param_df,'Selected Branch Drilldown':drill,'Selected Weekly Demand':weekly},notes),
        file_name=f'SpecGas_Network_Inventory_V4_{datetime.now():%Y%m%d}.xlsx',
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
except (ValueError,KeyError,TypeError,IndexError) as exc:
    st.error(f'Unable to analyze uploaded files: {exc}')
