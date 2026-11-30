"""Messer Spec Gas Network Inventory Optimization, V3 pilot.
Run: pip install streamlit pandas numpy openpyxl altair
     streamlit run app_v3.py
Inputs: MARC, MB51, verified sourcing master, revised integrated routing master.
Decision support only: no SAP updates. Assumptions: MTS, unit conversion 1:1.
"""
import io
import re
from collections import defaultdict, deque
from datetime import datetime
import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(page_title='Messer | Network Inventory Optimization', page_icon='📦', layout='wide')
st.markdown('<style>h1,h2,h3{color:#134395}</style>', unsafe_allow_html=True)
st.title('Network Inventory Optimization | Spec Gas')
st.caption('V3 pilot: branch delivery-cycle targets + filling-plant demand pooling. Recommendations require Supply Chain review.')
Z={'90%':1.282,'95%':1.645,'97.5%':1.96,'99%':2.326}

def norm(v):
    if pd.isna(v):return ''
    t=str(v).strip()
    if t.endswith('.0') and t[:-2].isdigit():t=t[:-2]
    return (t.lstrip('0') or '0') if t.isdigit() else t

@st.cache_data(show_spinner=False)
def load(data,sheet=0):return pd.read_excel(io.BytesIO(data),sheet_name=sheet,dtype=str,engine='openpyxl')

def numeric(v):return pd.to_numeric(v,errors='coerce')

def week_series(x,keys,weeks):
    # All weeks in the common observation window, including zero-demand weeks.
    x=x.copy();x['Week']=x['Posting Date'].dt.to_period('W-SUN').dt.start_time
    g=x.groupby(keys+['Week'],dropna=False)['Demand'].sum()
    return g

def find_series(grouped,key,weeks):
    try:return grouped.loc[key].reindex(weeks,fill_value=0).astype(float)
    except KeyError:return pd.Series(0.,index=weeks)

def schedule_gap(text):
    """Max gap between weekly delivery opportunities; no transit time implied."""
    s=str(text or '').lower()
    if any(k in s for k in ['as needed','as required','not specified','pending','biweekly']):
        if 'biweekly' in s:return 14,'Biweekly phase unverified'
        return np.nan,'Unscheduled/conditional delivery'
    if 'daily' in s:return 1,'Daily schedule (calendar-day approximation)'
    names=['mon','tue','wed','thu','fri','sat','sun']
    days=sorted({i for i,k in enumerate(names) if k in s})
    if not days:return np.nan,'Schedule not parseable'
    gaps=[(days[(i+1)%len(days)]-d)%7 or 7 for i,d in enumerate(days)]
    return max(gaps),'Scheduled maximum gap'

def route_graph(legs):
    edges=defaultdict(list)
    for _,r in legs.iterrows():
        a,b=norm(r['Origin Plant']),norm(r['Destination Plant'])
        if a and b and str(r.get('Policy','Baseline')).strip()=='Baseline':
            edges[a].append((b,str(r.get('Delivery Schedule',''))))
    return edges

def route_path(edges,source,dest):
    if source==dest:return [source],[]
    q=deque([(source,[source],[])]);visited={source}
    while q:
        node,path,schedules=q.popleft()
        for nxt,sch in edges.get(node,[]):
            if nxt==dest:return path+[nxt],schedules+[sch]
            if nxt not in visited:
                visited.add(nxt);q.append((nxt,path+[nxt],schedules+[sch]))
    return [],[]

def excel_export(sheets,notes):
    from openpyxl import Workbook
    from openpyxl.styles import Font,PatternFill
    from openpyxl.utils import get_column_letter
    w=Workbook();w.remove(w.active)
    for name,df in sheets.items():
        sh=w.create_sheet(name[:31]);sh.append(list(df.columns))
        for c in sh[1]:c.fill=PatternFill('solid',fgColor='134395');c.font=Font(color='FFFFFF',bold=True)
        for values in df.itertuples(index=False,name=None):
            sh.append([None if pd.isna(v) else v for v in values])
        sh.freeze_panes='D2';sh.auto_filter.ref=sh.dimensions
        for i,col in enumerate(df.columns,1):sh.column_dimensions[get_column_letter(i)].width=min(45,max(13,len(col)+2))
    sh=w.create_sheet('Methodology');sh.column_dimensions['A'].width=115
    for n in notes:sh.append([n])
    out=io.BytesIO();w.save(out);return out.getvalue()

with st.sidebar:
    st.header('Planning assumptions')
    service=st.selectbox('Cycle service level (normal approximation)',list(Z),index=1)
    months=st.slider('Complete calendar months of demand',3,36,12)
    min_weeks=st.number_input('Minimum observation weeks',4,104,26)
    min_active=st.number_input('Minimum active-demand weeks',1,52,8)
    st.divider()
    fallback_lt=st.number_input('Pilot branch transit/processing LT (calendar days)',0.,60.,0.,1.,help='0 = unknown; no order-up-to target. Positive values are assumptions, not validated route LT.')
    st.caption('Use 0 until transportation/receipt lead times are validated. Delivery frequency alone is not transit lead time.')

c1,c2=st.columns(2)
with c1:mf=st.file_uploader('MARC extract (.xlsx)',type='xlsx')
with c2:bf=st.file_uploader('MB51 extract: 601/641 (.xlsx)',type='xlsx')
network_file=st.file_uploader('Integrated Sourcing & Routing Master, revised (.xlsx)',type='xlsx')
if not all([mf,bf,network_file]):
    st.info('Upload MARC, MB51 and the revised integrated sourcing/routing workbook. No sample data is simulated.')
    st.stop()
try:
    m=load(mf.getvalue());b=load(bf.getvalue())
    net=network_file.getvalue()
    s=load(net,sheet='Integrated Master')
    r=load(net,sheet='Routing Legs')
    # The integrated master has one row per material + destination.
    s=s.rename(columns={'Filling Plant':'Filling Plant',
                        'Sourcing Plant':'Sourcing Plant',
                        'Destination Plant':'Destination Plant'})
    for label,df,required in [('MARC',m,['Material','Plnt','Safety Stock']),('MB51',b,['Material','Plant','Posting Date','Movement Type','Quantity']),('Sourcing',s,['Material','Destination Plant','Sourcing Plant','Filling Plant']),('Routing',r,['Origin Plant','Destination Plant','Delivery Schedule'])]:
        missing=[c for c in required if c not in df.columns]
        if missing:raise ValueError(f'{label}: missing columns {missing}')
    for df,col in [(m,'Plnt'),(b,'Plant'),(s,'Destination Plant'),(s,'Sourcing Plant'),(s,'Filling Plant'),(r,'Origin Plant'),(r,'Destination Plant')]:df[col]=df[col].map(norm)
    for df in [m,b,s]:df['Material']=df['Material'].map(norm)
    if m.duplicated(['Material','Plnt']).any():raise ValueError('MARC contains duplicate Material + Plnt records')
    if s.duplicated(['Material','Destination Plant']).any():raise ValueError('Sourcing master contains duplicate Material + Destination Plant records')
    b['Posting Date']=pd.to_datetime(b['Posting Date'],errors='coerce')
    b['Movement Type']=numeric(b['Movement Type']);b['Quantity']=numeric(b['Quantity'])
    m['Safety Stock']=numeric(m['Safety Stock']).fillna(0)
    for c in ['TRLT','PDT','GRT']:
        if c not in m:m[c]=0
        m[c]=numeric(m[c]).fillna(0)
    first=pd.Timestamp.today().normalize().replace(day=1)
    last_month=first-pd.Timedelta(days=1)
    selected=st.date_input('Last complete demand month',last_month.date())
    end_month=pd.Timestamp(selected).replace(day=1)+pd.offsets.MonthBegin(1)
    if end_month>first:raise ValueError('Select a complete month')
    start_month=end_month-pd.DateOffset(months=months)
    start=start_month+pd.Timedelta(days=(7-start_month.weekday())%7)
    end=end_month-pd.Timedelta(days=end_month.weekday())
    weeks=pd.date_range(start,end-pd.Timedelta(days=1),freq='W-MON')
    if len(weeks)<2:raise ValueError('Not enough complete weeks')
    b=b.loc[b['Posting Date'].ge(start)&b['Posting Date'].lt(end)&b['Movement Type'].isin([601,641])].copy()
    bad=int(b['Quantity'].isna().sum());b=b.dropna(subset=['Quantity'])
    b['Demand']=b['Quantity'].abs()
    sales=week_series(b[b['Movement Type']==601],['Material','Plant'],weeks)
    transfers=week_series(b[b['Movement Type']==641],['Material','Plant'],weeks)
    edges=route_graph(r)
    marc=m.set_index(['Material','Plnt'])
    branch_rows=[];pool=defaultdict(lambda:pd.Series(0.,index=weeks));pool_members=defaultdict(set)
    for _,row in s.iterrows():
        mat,dest,source,fill=[row[k] for k in ['Material','Destination Plant','Sourcing Plant','Filling Plant']]
        if not mat or not dest:continue
        customer=find_series(sales,(mat,dest),weeks)
        sto=find_series(transfers,(mat,dest),weeks)
        if dest.startswith('2') and fill:
            pool[(mat,fill)]=pool[(mat,fill)]+customer
            pool_members[(mat,fill)].add(dest)
        if not dest.startswith('2'):continue
        path,schedules=route_path(edges,source,dest)
        final_schedule=schedules[-1] if schedules else ''
        gap,gap_note=schedule_gap(final_schedule)
        avg=float(customer.mean());sd=float(customer.std(ddof=1));active=int((customer>0).sum())
        current=float(marc.loc[(mat,dest),'Safety Stock']) if (mat,dest) in marc.index else np.nan
        lt=float(fallback_lt) if fallback_lt>0 else np.nan
        # For periodic review with uncertain lead time, calculate coverage for R only,
        # but do not mislabel that as a validated inventory-position target.
        coverage=np.ceil(avg*gap/7) if pd.notna(gap) else np.nan
        period=gap+lt if pd.notna(gap) and pd.notna(lt) else np.nan
        ss=np.ceil(Z[service]*sd*np.sqrt(period/7)) if pd.notna(period) else np.nan
        target=np.ceil(avg*period/7+ss) if pd.notna(ss) else np.nan
        issues=[]
        if not path:issues.append('Route missing')
        if pd.isna(gap):issues.append('Frequency missing')
        if pd.isna(lt):issues.append('Transit/receipt LT unknown')
        if active<min_active:issues.append('Intermittent demand')
        if len(weeks)<min_weeks:issues.append('Short history')
        if not fill:issues.append('Filling origin missing')
        branch_rows.append({'Material':mat,'Plant':dest,'Branch':row.get('Destination Name',''),
            'Source Plant':source,'Filling Plant':fill,'Route':' > '.join(path),'Final Delivery Schedule':final_schedule,
            'Max Delivery Gap Days':gap,'Gap Note':gap_note,'Pilot LT Days':lt,
            'Customer 601 Qty':round(float(customer.sum()),1),'STO 641 Qty':round(float(sto.sum()),1),
            'Avg Weekly Customer Demand':round(avg,2),'Std Dev Weekly':round(sd,2),'Active Weeks':active,
            'Delivery Cycle Coverage Units':coverage,'Modeled Branch SS':ss,
            'Order-up-to Inventory Position':target,'Current MARC SS':current,
            'Status':'Review required' if issues else 'Pilot estimate only','Exceptions':'; '.join(issues)})
    branch=pd.DataFrame(branch_rows)
    # Pool customer consumption by true filling origin, never count 641 transfers again.
    filling_rows=[]
    for (mat,fill),series in pool.items():
        mean=float(series.mean());sd=float(series.std(ddof=1));active=int((series>0).sum())
        mr=marc.loc[(mat,fill)] if (mat,fill) in marc.index else None
        lt=float(mr['TRLT'] if mr['TRLT']>0 else mr['PDT']+mr['GRT']) if mr is not None else np.nan
        current=float(mr['Safety Stock']) if mr is not None else np.nan
        ss=np.ceil(Z[service]*sd*np.sqrt(lt/7)) if pd.notna(lt) and lt>0 else np.nan
        notes=[]
        if not pd.notna(lt) or lt<=0:notes.append('Production LT unavailable')
        if active<min_active:notes.append('Intermittent demand')
        if len(weeks)<min_weeks:notes.append('Short history')
        notes.append('Customer 601 only; verify completeness of downstream branch scope')
        filling_rows.append({'Material':mat,'Filling Plant':fill,'Branches in Pool':len(pool_members[(mat,fill)]),
            'Downstream Customer Qty':round(float(series.sum()),1),'Avg Weekly Demand':round(mean,2),
            'Std Dev Pooled Weekly':round(sd,2),'Active Weeks':active,'Production LT Days':lt,
            'Modeled Pooled SS':ss,'Current MARC SS':current,'Status':'Scenario for review','Notes':'; '.join(notes)})
    filling=pd.DataFrame(filling_rows)
    st.subheader('Network coverage')
    a,b1,c,d=st.columns(4)
    a.metric('Branch material-plants',len(branch));b1.metric('Route mapped',int((branch['Route']!='').sum()))
    c.metric('Branch targets calculated',int(branch['Order-up-to Inventory Position'].notna().sum()))
    d.metric('Filling material-pools',len(filling))
    st.warning('The branch order-up-to target requires transportation/receiving LT. When pilot LT is 0, targets remain blank. No automatic SAP updates. MB51 excludes reversals.')
    tab1,tab2,tab3=st.tabs(['Branch Inventory','Filling Plant Inventory','Exceptions'])
    with tab1:
        st.caption('Delivery-cycle coverage is shown separately from safety stock and the order-up-to inventory-position target.')
        st.dataframe(branch,use_container_width=True,hide_index=True,height=530)
    with tab2:
        st.caption('Pooled demand is based on customer GI 601 at branches mapped to the filling plant, avoiding duplicate STO 641 counting. Incomplete network coverage can understate filling-plant demand.')
        st.dataframe(filling,use_container_width=True,hide_index=True,height=530)
    with tab3:
        st.dataframe(branch[branch['Exceptions']!=''],use_container_width=True,hide_index=True,height=450)
    notes=[f'Generated {datetime.now():%Y-%m-%d %H:%M}',f'Window {start.date()} to {(end-pd.Timedelta(days=1)).date()}',
        f'Service level {service}',f'Branch pilot lead time assumption {fallback_lt} calendar days (0 means unavailable)',
        'All materials MTS and quantities 1:1 as confirmed by business.',
        'MB51 601 and 641 are gross outbound issues; reversals not included.',
        'Branch inventory position = mean daily customer demand * (max delivery gap + transit LT) + Z * weekly std dev * sqrt((max gap + transit LT)/7).',
        'Max delivery gap is a scheduled opportunity gap; not transit lead time or necessarily order review period.',
        'Filling pooled demand sums synchronized branch customer 601 weekly demand by material and verified filling origin.',
        'Filling pooled SS uses filling MARC TRLT, falling back to PDT+GRT; excludes upstream source constraints.',
        'Partial network coverage, mixed customer/transfer roles, and unvalidated delivery cutoffs require review.',
        'Do not compare inventory-position targets directly with SAP MARC safety stock; these are different parameters.']
    st.download_button('Download V3 analysis Excel',excel_export({'Branch Inventory':branch,'Filling Plant':filling,'Branch Exceptions':branch[branch['Exceptions']!='']},notes),
        file_name=f'SpecGas_Network_Inventory_Pilot_{datetime.now():%Y%m%d}.xlsx',
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
except (ValueError,KeyError,TypeError,IndexError) as e:
    st.error(f'Unable to analyze uploaded files: {e}')
