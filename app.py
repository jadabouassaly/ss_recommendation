"""Messer Safety Stock Recommendation Tool. Run: streamlit run app.py
Dependencies: streamlit pandas numpy openpyxl altair
Assumptions: all uploaded materials MTS; 1:1 quantity units; MB51 contains 601/641 only.
"""
import io
from datetime import datetime
from pathlib import Path
import altair as alt
import numpy as np
import pandas as pd
import streamlit as st

BRANCHES = dict(line.split('|', 1) for line in '''2223|Kingston
2344|Barrie
2233|Whitby
2343|Bracebridge
2231|Belleville
2332|Brampton
2330|Etobicoke
2345|Concord
2243|Sudbury
2323|Chatham
2304|Cambridge
2321|Sarnia
2335|Stoney Creek
2327|Stratford
2324|London
2336|St. Catharines
2322|Windsor
2220|Brockville
2221|Cornwall
2210|Ottawa
2241|Pembroke
2143|Sorel
2123|St Hubert
2118|St Jean-Sur Richelieu
2130|Joliette
2251|Matagami
2110|St-Leonard (Branch & Mtl Offices)
2250|Rouyn
2117|Sherbrooke
2111|St Laurent
2502|Terrebonne
2253|Timmins
2252|Val D'or
2150|Bathurst
2140|Beauce
2104|Chicoutimi
2120|Drummondville
2151|Halifax
2153|Hartland
2146|Levis
2152|Moncton
2141|Quebec City
2142|Riviere du Loup
2113|Sept-Iles
2133|Trois Rivieres
2420|Calgary
2418|Red Deer
2425|Lethbridge
2423|Winnipeg
2414|Saskatoon
2413|Lloydminster
2412|Fort McMurray
2421|Regina
2410|Nisku
2430|Langley
2440|Nanaimo
2442|Victoria
2435|Fort St John
2417|Grande Prairie
1372|Aurora (refrigerants)
1373|Brampton
1480|Calgary
1473|Edmonton Spec Gas
1471|Langley
1173|Moncton
1170|Montreal
1171|Quebec City
1172|Rouyn
1175|St-Jean (Cyl Mtnce Plant)
1371|Whitby Spec Gas
1472|Winnipeg'''.splitlines())
SPT = dict(line.split('|', 1) for line in '''1A|Montreal Compressed Plant
1B|Quebec City Comp Plant
1E|Toronto Compressed
1F|Nisku Compressed Plant
1G|Langley Compressed Plant
1H|2919 National WH CA
1K|Aurora Refrigerant Plant
1M|Whitby Spec Gas Plant
1N|Edmonton Spec Gas Plant
1O|Whitby Spec Gas G&G
1Q|Brampton Filling Plant
1R|Lasalle Compressed Plant
1S|Calgary Compressed Plant
1T|Magog Compressed Plant
1V|2103 Gantec CA
1W|2125 ESQ CA
1X|2350 Polysafe CA
30|Subcontracting
7A|2145 ESQ Quebec
7H|2917 CA Eastern DC
VC|Consignment'''.splitlines())
SPT_IDS = {'1H':'2919','1M':'1371','1N':'1473','1V':'2103','1W':'2125','1X':'2350','7A':'2145','7H':'2917'}
Z = {'90%':1.282,'95%':1.645,'97.5%':1.960,'99%':2.326}
ROLE_SIGNALS = {'Mixed':['Customer 601','STO 641'], 'Customer-serving':['Customer 601'], 'Distribution':['STO 641'], 'Filling/source':['Customer 601','STO 641']}

st.set_page_config(page_title='Safety Stock Recommendation Tool', page_icon='📦', layout='wide')
st.markdown('<style>h1,h2,h3{color:#134395}</style>', unsafe_allow_html=True)
logo = Path(__file__).with_name('messer_logo.png')
if logo.exists(): st.image(str(logo), width=145)
st.title('Safety Stock Recommendation Tool')
st.caption('Plant-level A-product analysis | MARC + MB51 | All materials MTS; units 1:1')


def key(v):
    if pd.isna(v): return ''
    s = str(v).strip()
    if s.endswith('.0') and s[:-2].isdigit(): s = s[:-2]
    return (s.lstrip('0') or '0') if s.isdigit() else s


@st.cache_data(show_spinner=False)
def load(data):
    return pd.read_excel(io.BytesIO(data), dtype=str)


def calculate(marc, mb51, start, end, roles, z, min_weeks, min_active, lt_mode, use_dos, dos):
    m, x = marc.copy(), mb51.copy()
    for name, df, required in [('MARC',m,['Material','Plnt','Safety Stock']),('MB51',x,['Material','Plant','Movement Type','Posting Date','Quantity'])]:
        missing = [c for c in required if c not in df.columns]
        if missing: raise ValueError(f'{name} missing columns: {missing}')
    for df, pc in [(m,'Plnt'),(x,'Plant')]:
        df['Material'] = df['Material'].map(key)
        df[pc] = df[pc].map(key)
    if m.duplicated(['Material','Plnt']).any(): raise ValueError('Duplicate MARC Material + Plnt rows')
    for c in ['Safety Stock','TRLT','PDT','GRT']:
        if c not in m: m[c] = 0
        m[c] = pd.to_numeric(m[c], errors='coerce').fillna(0)
    for c in ['ABC','Typ','MRPCn','ProcType','SPT','Reorder Point','Fix. lot size','Min. Lot Sze','Max. Lot Size','Rounding val.']:
        if c not in m: m[c] = ''
    x['Posting Date'] = pd.to_datetime(x['Posting Date'], errors='coerce')
    x['Movement Type'] = pd.to_numeric(x['Movement Type'], errors='coerce')
    x['Quantity'] = pd.to_numeric(x['Quantity'], errors='coerce')
    x = x.loc[x['Posting Date'].ge(start)&x['Posting Date'].lt(end)&x['Movement Type'].isin([601,641])].copy()
    invalid = int(x['Quantity'].isna().sum())
    x = x.dropna(subset=['Quantity'])
    x['Signal'] = x['Movement Type'].map({601:'Customer 601',641:'STO 641'})
    x['Outbound'] = x['Quantity'].abs()
    x['Week'] = x['Posting Date'].dt.to_period('W-SUN').dt.start_time
    weeks = pd.date_range(start,end-pd.Timedelta(days=1),freq='W-MON')
    if len(weeks)<2: raise ValueError('At least two complete weeks required')
    grouped = x.groupby(['Material','Plant','Signal','Week'])['Outbound'].sum()
    desc = x.dropna(subset=['Material Description']).drop_duplicates(['Material','Plant']).set_index(['Material','Plant'])['Material Description'].to_dict() if 'Material Description' in x else {}
    rows, charts = [], {}
    for _,r in m.iterrows():
        mat,plant = r['Material'],r['Plnt']
        signals={}
        for signal in ['Customer 601','STO 641']:
            try: values=grouped.loc[(mat,plant,signal)].reindex(weeks,fill_value=0).astype(float)
            except KeyError: values=pd.Series(0.0,index=weeks)
            signals[signal]=values
        role=roles.get(plant,'Mixed')
        used=ROLE_SIGNALS[role]
        selected=sum((signals[s] for s in used),pd.Series(0.0,index=weeks))
        mean=float(selected.mean()); std=float(selected.std(ddof=1)); active=int((selected>0).sum())
        lt=float(r['TRLT'] if lt_mode.startswith('TRLT') and r['TRLT']>0 else r['PDT']+r['GRT'])
        stat=z*std*np.sqrt(lt/7) if lt>0 else np.nan
        dos_buffer=mean/7*dos
        candidate=max(stat,dos_buffer) if use_dos and pd.notna(stat) else stat
        notes=[]
        if lt<=0: notes.append('Missing lead time')
        if len(weeks)<min_weeks: notes.append('Insufficient observation weeks')
        if active==0: notes.append('No recorded demand')
        elif active<min_active: notes.append('Intermittent demand: review')
        eligible=lt>0 and len(weeks)>=min_weeks and active>=min_active and pd.notna(candidate)
        rec=int(np.ceil(candidate)) if eligible else np.nan
        raw_spt=str(r['SPT']).strip().upper() if pd.notna(r['SPT']) else ''
        local=raw_spt in ('','NONE','NAN')
        source_type='Local filling' if local else ('Special procurement' if raw_spt in SPT else 'Unmapped SPT')
        source_name=BRANCHES.get(plant,'Unmapped') if local else SPT.get(raw_spt,'Unknown SPT')
        source_plant=plant if local else SPT_IDS.get(raw_spt,'')
        if source_type=='Unmapped SPT': notes.append('Unknown SPT: confirm sourcing')
        rows.append({'Material':mat,'Plant':plant,'Branch Name':BRANCHES.get(plant,'Unmapped'),
            'Description':desc.get((mat,plant),''),'ABC':r['ABC'],'MRP Type':r['Typ'],'MRP Controller':r['MRPCn'],
            'ProcType':r['ProcType'],'SPT':raw_spt,'Supply Type':source_type,'Source Plant':source_plant,'Source Name':source_name,
            'Planning':'MTS (assumed)','Unit Conversion':'1:1 (assumed)','Plant Role':role,'Demand Used': ' + '.join(used),
            'Customer 601 Qty':round(float(signals['Customer 601'].sum()),2),
            'STO 641 Qty':round(float(signals['STO 641'].sum()),2),
            'Selected Demand Qty':round(float(selected.sum()),2),'Weeks':len(weeks),'Active Weeks':active,
            'Avg Weekly Demand':round(mean,2),'Std Dev Weekly':round(std,2),'CV':round(std/mean,2) if mean>0 else np.nan,
            'Lead Time Days':round(lt,2),'Statistical SS':round(stat,2) if pd.notna(stat) else np.nan,
            'DoS Buffer':round(dos_buffer,2),'Current SS':float(r['Safety Stock']),
            'Recommended SS':rec,'Delta':rec-float(r['Safety Stock']) if eligible else np.nan,
            'Reorder Point':r['Reorder Point'],'Fix. lot size':r['Fix. lot size'],
            'Min. Lot Sze':r['Min. Lot Sze'],'Max. Lot Size':r['Max. Lot Size'],
            'Rounding val.':r['Rounding val.'],
            'Status':'Candidate for approval' if eligible else 'Review required','Notes':'; '.join(notes)})
        charts[(mat,plant)]=pd.DataFrame({'Week':weeks,'Customer 601':signals['Customer 601'].values,
                                         'STO 641':signals['STO 641'].values,'Selected demand':selected.values})
    return pd.DataFrame(rows),charts,len(weeks),invalid


def demand_chart(df):
    """Grouped source bars plus an overlaid selected-demand line, never stacked."""
    sources=df.melt(id_vars='Week',value_vars=['Customer 601','STO 641'],var_name='Demand source',value_name='Quantity')
    base=alt.Chart(sources).mark_bar(size=9).encode(
        x=alt.X('Week:T',title='Week starting',axis=alt.Axis(format='%b %d')),
        xOffset=alt.XOffset('Demand source:N',sort=['Customer 601','STO 641']),
        y=alt.Y('Quantity:Q',title='Units',scale=alt.Scale(zero=True)),
        color=alt.Color('Demand source:N',scale=alt.Scale(domain=['Customer 601','STO 641'],range=['#134395','#7BB6EB'])),
        tooltip=[alt.Tooltip('Week:T',format='%Y-%m-%d'), 'Demand source:N',alt.Tooltip('Quantity:Q',format='.0f')])
    line=alt.Chart(df).mark_line(color='#E3312A',strokeWidth=3,point=True).encode(
        x='Week:T',y='Selected demand:Q',
        tooltip=[alt.Tooltip('Week:T',format='%Y-%m-%d'),alt.Tooltip('Selected demand:Q',format='.0f')])
    return (base+line).resolve_scale(y='shared').properties(height=340)


def excel_bytes(df,settings):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill,Font
    from openpyxl.utils import get_column_letter
    wb=Workbook(); ws=wb.active; ws.title='Recommendations'
    ws.append(list(df.columns))
    for cell in ws[1]: cell.fill=PatternFill('solid',fgColor='134395');cell.font=Font(color='FFFFFF',bold=True)
    for row in df.itertuples(index=False,name=None):
        ws.append([None if pd.isna(v) else v for v in row])
    for i,c in enumerate(df.columns,1): ws.column_dimensions[get_column_letter(i)].width=min(42,max(13,len(c)+3))
    ws.freeze_panes='D2';ws.auto_filter.ref=ws.dimensions
    notes=wb.create_sheet('Methodology')
    for line in [f'Generated: {datetime.now():%Y-%m-%d %H:%M}',*[f'{k}: {v}' for k,v in settings.items()],
        'All uploaded materials assumed MTS; quantities assumed 1:1.',
        '601 and 641 only. Reversals excluded, so demand may be overstated.',
        'Selected demand is based on the plant role; it is NOT an additional demand stream.',
        'Statistical SS = Z * weekly standard deviation * sqrt(lead time days / 7).',
        'Lead-time variability is not modeled. No-demand and intermittent products require review.',
        'SPT mapping indicates assumed sourcing; it does not alter demand or safety stock calculations.',
        'Approval required before changing SAP planning parameters.']:
        notes.append([line])
    notes.column_dimensions['A'].width=115
    output=io.BytesIO();wb.save(output);return output.getvalue()

with st.sidebar:
    st.header('Parameters')
    service=st.selectbox('Cycle service level',list(Z),index=1)
    months=st.slider('Complete calendar months',3,36,12)
    min_weeks=st.number_input('Minimum observation weeks',4,104,26)
    min_active=st.number_input('Minimum weeks with demand',1,52,8)
    lt_mode=st.radio('Lead time',['TRLT with PDT+GRT fallback','PDT+GRT'])
    use_dos=st.checkbox('Apply Days of Supply floor',False)
    dos=st.slider('DoS floor days',5,60,15,5,disabled=not use_dos)
    threshold=st.number_input('Alignment threshold',0,100,5)

c1,c2=st.columns(2)
with c1: marc_file=st.file_uploader('MARC extract (.xlsx)',type='xlsx')
with c2: mb51_file=st.file_uploader('MB51 601/641 extract (.xlsx)',type='xlsx')
if not (marc_file and mb51_file):
    st.info('Upload both SAP extracts to begin.');st.stop()
try:
    marc=load(marc_file.getvalue());mb51=load(mb51_file.getvalue())
    if 'Plnt' not in marc: raise ValueError('MARC must contain Plnt')
    plants=sorted(set(marc['Plnt'].map(key))-{''})
    st.subheader('Plant demand roles')
    st.caption('Mixed and Filling/source include both 601 and 641; Customer-serving uses 601; Distribution uses 641.')
    roles_df=pd.DataFrame({'Plant':plants,'Branch Name':[BRANCHES.get(p,'Unmapped') for p in plants],'Role':['Mixed']*len(plants)})
    edited=st.data_editor(roles_df,hide_index=True,disabled=['Plant','Branch Name'],
        column_config={'Role':st.column_config.SelectboxColumn('Role',options=list(ROLE_SIGNALS),required=True)},use_container_width=True)
    roles=dict(zip(edited['Plant'],edited['Role']))
    first_this_month=pd.Timestamp.today().normalize().replace(day=1)
    last_day=(first_this_month-pd.Timedelta(days=1)).date()
    chosen=st.date_input('Last complete month (any date within month)',last_day)
    month_end=pd.Timestamp(chosen).replace(day=1)+pd.offsets.MonthBegin(1)
    if month_end>first_this_month: raise ValueError('Selected month is incomplete')
    month_start=month_end-pd.DateOffset(months=months)
    start=month_start+pd.Timedelta(days=(7-month_start.weekday())%7)
    end=month_end-pd.Timedelta(days=month_end.weekday())
    st.caption(f'Complete weeks: {start:%Y-%m-%d} through {(end-pd.Timedelta(days=1)):%Y-%m-%d}')
    df,charts,nweeks,invalid=calculate(marc,mb51,start,end,roles,Z[service],min_weeks,min_active,lt_mode,use_dos,dos)
    if invalid: st.warning(f'{invalid} MB51 rows had invalid quantities and were excluded.')
    st.warning('601/641 only: reversals are not netted. Recommendations require operational validation.')
    eligible=df['Status'].eq('Candidate for approval')
    under=int((df.loc[eligible,'Delta']>threshold).sum());over=int((df.loc[eligible,'Delta'] < -threshold).sum())
    st.subheader('Summary')
    for col,label,value in zip(st.columns(5),['Material-plants','Increase candidates','Aligned','Decrease candidates','Review required'],
        [len(df),under,int(eligible.sum())-under-over,over,int((~eligible).sum())]): col.metric(label,value)
    st.subheader('Recommendations')
    filt=st.multiselect('Filter by status',sorted(df['Status'].unique()))
    st.dataframe(df[df['Status'].isin(filt)] if filt else df,use_container_width=True,hide_index=True,height=480)
    st.subheader('Material + plant drill-down')
    pairs=list(charts)
    if pairs:
        selected=st.selectbox('Material | Plant',pairs,format_func=lambda p:f'{p[0]} | {p[1]} - {BRANCHES.get(p[1],"Unmapped")}')
        record=df.loc[(df['Material']==selected[0])&(df['Plant']==selected[1])].iloc[0]
        st.caption(f"**Demand used:** {record['Demand Used']} | **Plant role:** {record['Plant Role']} | **Replenishment source:** {record['Source Name']}")
        st.altair_chart(demand_chart(charts[selected]),use_container_width=True)
        st.caption('Blue bars show separate outbound demand sources. The red line shows the demand used in the safety stock calculation; it is not additional demand.')
        st.dataframe(df.loc[(df['Material']==selected[0])&(df['Plant']==selected[1])],hide_index=True,use_container_width=True)
    settings={'Service':service,'History months':months,'Weeks':nweeks,'Start':start.date(),
        'End':(end-pd.Timedelta(days=1)).date(),'Lead time':lt_mode,'DoS floor':use_dos,'DoS days':dos}
    st.download_button('Download formatted Excel',excel_bytes(df,settings),
        file_name=f'SS_Recommendations_{datetime.now():%Y%m%d}.xlsx',
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
except (ValueError,KeyError,TypeError) as exc:
    st.error(f'Unable to analyze the extracts: {exc}')
