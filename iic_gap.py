"""Single-workbook IIC capacity gap studio. All rates in mbd."""
import io
import re
from html import escape
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title='IIC Capacity Gap Studio',page_icon='💧',layout='wide')
st.markdown('''<style>.block-container{padding-top:1.1rem;max-width:1750px}div[data-testid="stMetric"]{background:#f1f6fb;padding:12px;border-radius:10px;border:1px solid #dce7f2}</style>''',unsafe_allow_html=True)
st.title('💧 IIC Capacity Gap Studio')
st.caption('One full IIC workbook | Well → Manifold → CPS → Final IIC | Rates in mbd')
GROUPS=[(17,19,'CPS1'),(20,21,'CPS2'),(22,23,'CPS3'),(24,26,'CPS4'),(27,31,'CPS5'),(33,34,'CPS6'),(35,38,'CPS7'),(44,46,'PWRI1')]
DETAIL=['CPS','Manifold','RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','MF_CAPACITY','MF_RATE','CPS_CAPACITY','CPS_RATE','IIC','WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT','CPS_GAP_AGREED','CPS_GAP_RMT']
HEADERS=['CPS','Manifold','RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','Manifold Capacity','Manifold Injection Rate','Maximum CPS Capacity','CPS Injection Rate','IIC','Well Constraint to RMT Target+OE, mbd','MF Constraint to Agreed Target, mbd','MF Constraint to RMT+OE Target, mbd','CPS Constraint to Agreed Target, mbd','CPS Constraint to RMT+OE Target, mbd']

def norm_cps(v):
    s=str(v).strip().upper().replace(' ','').replace('-','')
    m=re.search(r'CPS0*(\d+)',s)
    return 'CPS'+str(int(m.group(1))) if m else s

def norm_mf(v):
    s=str(v).strip().upper()
    if 'PWRI' in s or '/PM' in s:return 'PWRI'
    if 'STATION' in s or '/SM' in s or s=='SM':return 'SM'
    m=re.search(r'FM\s*0*(\d+)',s)
    return 'FM'+m.group(1).zfill(2) if m else s

def num(series):return pd.to_numeric(series,errors='coerce').fillna(0)/1000

@st.cache_data(show_spinner=False)
def load_iic(blob):
    book=pd.ExcelFile(io.BytesIO(blob),engine='openpyxl')
    if 'Input Summary' not in book.sheet_names:raise ValueError('The workbook needs an Input Summary sheet (headers on row 4, columns A:I).')
    raw=pd.read_excel(book,sheet_name='Input Summary',header=3,usecols='A:I')
    raw.columns=['Well','Status','Reservoir','CPS','Manifold','RMT_OE','Well Constrained','Well Technical','AGREED_TARGET']
    raw=raw[raw.Well.notna() & raw.Reservoir.notna()].copy()
    raw['Well']=raw.Well.astype(str).str.strip().str.upper()
    raw['CPS']=raw.CPS.map(norm_cps);raw['Manifold']=raw.Manifold.map(norm_mf)
    raw['Status']=raw.Status.fillna('Unknown').astype(str)
    for c in ['RMT_OE','Well Constrained','Well Technical','AGREED_TARGET']:raw[c]=num(raw[c])
    raw['WELL_CAPACITY']=raw['Well Constrained'];raw['RMT_TARGET']=0.0
    if 'RMT' in book.sheet_names:
        r=pd.read_excel(book,sheet_name='RMT');r.columns=[str(x).strip() for x in r.columns]
        if 'Well' in r:
            r=r[r.Well.notna()].copy();r['Well']=r.Well.astype(str).str.strip().str.upper()
            col=next((c for c in r if 'IIC_RMT Rate' in c),None)
            if col:
                targets=pd.to_numeric(r[col],errors='coerce').groupby(r.Well).sum()/1000
                raw['RMT_TARGET']=raw.Well.map(targets).fillna(0)
    raw['System']=np.where(raw.Manifold.eq('PWRI'),'PWRI1',raw.CPS)
    raw['Facility Manifold']=np.where(raw.Manifold.eq('PWRI'),raw.CPS+'_SM',raw.Manifold)
    caps=[]
    if 'IIC Decision-Revised' in book.sheet_names:
        ws=pd.read_excel(book,sheet_name='IIC Decision-Revised',header=None)
        for start,end,cps in GROUPS:
            for row in range(start,end+1):
                if row>len(ws):continue
                z=ws.iloc[row-1]
                mf=norm_mf(z.iloc[13]) if len(z)>13 and pd.notna(z.iloc[13]) else ''
                if not mf or mf=='NAN':continue
                if cps=='PWRI1':mf='CPS'+str([1,4,5][row-44])+'_SM'
                mf_cap=pd.to_numeric(z.iloc[15],errors='coerce') if len(z)>15 else np.nan
                cps_cap=pd.to_numeric(z.iloc[10],errors='coerce') if row==start and len(z)>10 else np.nan
                caps.append({'CPS':cps,'Manifold':mf,'MF Capacity':mf_cap,'CPS Capacity':cps_cap})
    return raw,pd.DataFrame(caps,columns=['CPS','Manifold','MF Capacity','CPS Capacity'])

def build_gap(wells,caps):
    d=wells.copy();d['WELL_GAP']=np.minimum(0,d.WELL_CAPACITY-d.RMT_OE)
    mf=d.groupby(['System','Facility Manifold'],as_index=False).agg(RMT_OE=('RMT_OE','sum'),RMT_TARGET=('RMT_TARGET','sum'),WELL_CAPACITY=('WELL_CAPACITY','sum'),AGREED_TARGET=('AGREED_TARGET','sum'),WELL_GAP=('WELL_GAP','sum'))
    mf=mf.rename(columns={'System':'CPS','Facility Manifold':'Manifold'})
    limits=caps.groupby(['CPS','Manifold'],as_index=False).agg({'MF Capacity':'max','CPS Capacity':'max'}) if len(caps) else pd.DataFrame(columns=['CPS','Manifold','MF Capacity','CPS Capacity'])
    mf=mf.merge(limits,on=['CPS','Manifold'],how='left',validate='one_to_one').rename(columns={'MF Capacity':'MF_CAPACITY','CPS Capacity':'CPS_CAPACITY'})
    mf['MF_RATE']=np.minimum(mf.AGREED_TARGET,mf.MF_CAPACITY.fillna(np.inf))
    mf['MF_GAP_AGREED']=-np.maximum(0,mf.AGREED_TARGET-mf.MF_CAPACITY.fillna(np.inf))
    mf['MF_GAP_RMT']=-np.maximum(0,mf.RMT_OE-mf.MF_CAPACITY.fillna(np.inf))
    cps=mf.groupby('CPS',as_index=False).agg(available=('MF_RATE','sum'),agreed=('AGREED_TARGET','sum'),target=('RMT_OE','sum'))
    cap=limits.groupby('CPS',as_index=False)['CPS Capacity'].max().rename(columns={'CPS Capacity':'CPS_CAPACITY'})
    cps=cps.merge(cap,on='CPS',how='left')
    cps['CPS_RATE']=np.minimum(cps.available,cps.CPS_CAPACITY.fillna(np.inf))
    cps['CPS_GAP_AGREED']=-np.maximum(0,cps.agreed-cps.CPS_CAPACITY.fillna(np.inf))
    cps['CPS_GAP_RMT']=-np.maximum(0,cps.target-cps.CPS_CAPACITY.fillna(np.inf))
    mf=mf.drop(columns=['CPS_CAPACITY']).merge(cps[['CPS','CPS_CAPACITY','CPS_RATE','CPS_GAP_AGREED','CPS_GAP_RMT']],on='CPS',how='left')
    mf['IIC']=mf.CPS_RATE
    order={name:i for i,(_,_,name) in enumerate(GROUPS)}
    mf['_sort']=mf.CPS.map(order).fillna(100)
    return mf.sort_values(['_sort','Manifold']).drop(columns='_sort').reset_index(drop=True)

def totals(g):
    cps=g.drop_duplicates('CPS')
    return {'RMT_OE':g.RMT_OE.sum(),'RMT_TARGET':g.RMT_TARGET.sum(),'WELL_CAPACITY':g.WELL_CAPACITY.sum(),'AGREED_TARGET':g.AGREED_TARGET.sum(),'MF_CAPACITY':g.MF_CAPACITY.sum(min_count=1),'MF_RATE':g.MF_RATE.sum(),'CPS_CAPACITY':cps.CPS_CAPACITY.sum(min_count=1),'CPS_RATE':cps.CPS_RATE.sum(),'IIC':cps.IIC.sum(),'WELL_GAP':g.WELL_GAP.sum(),'MF_GAP_AGREED':g.MF_GAP_AGREED.sum(),'MF_GAP_RMT':g.MF_GAP_RMT.sum(),'CPS_GAP_AGREED':cps.CPS_GAP_AGREED.sum(),'CPS_GAP_RMT':cps.CPS_GAP_RMT.sum()}

def visible(g):
    v=g[DETAIL].copy()
    for col in ['CPS_CAPACITY','CPS_RATE','IIC','CPS_GAP_AGREED','CPS_GAP_RMT']:
        v.loc[v.CPS.duplicated(),col]=np.nan
    v['CPS']=g.CPS.where(~g.CPS.duplicated(),'')
    return v

def gap_color(value):
    if pd.isna(value):return 'FFFFFF'
    if value<=-25:return 'BD4B16'
    if value<=-15:return 'DC7B22'
    if value<=-7:return 'FFC000'
    if value<0:return 'E4F2D9'
    return 'D9F0D0'

def html_gap(g,label,font='Arial',palette='Ocean',font_size=12):
    t=totals(g)
    css='''<style>body{font-family:Arial,sans-serif;color:#222}h3{font-size:19px}.wrap{overflow-x:auto}table{border-collapse:collapse;min-width:1500px;width:100%;font-size:12px}th,td{border:1px solid #aaa;padding:7px 6px;text-align:right}th{text-align:center;white-space:normal}td{white-space:nowrap}.center{text-align:center}.end td{border-bottom:2px solid #333}.total td{font-weight:bold;border-top:3px solid #333}.green{background:#e0efd5}.yellow{background:#f6c345}.orange{background:#c96525}</style>'''
    css=css.replace('font-family:Arial',f'font-family:{font}').replace('font-size:12px',f'font-size:{font_size}px')
    for old,new in zip(['#e0efd5','#f6c345','#c96525'],PALETTES[palette]['heat']):css=css.replace(old,new)
    def f(v):return '' if pd.isna(v) else f'{v:,.1f}'
    def cell(v,span=1,kind='',text=False):
        return f'<td class="{kind}"'+(f' rowspan="{span}"' if span>1 else '')+'>'+(escape(str(v)) if text else f(v))+'</td>'
    def heat(v):return 'orange' if abs(v)>=20 else 'yellow' if abs(v)>=7 else 'green'
    top='<tr><th colspan="2"></th><th colspan="2">RESERVOIR</th><th colspan="2">WELL</th><th colspan="2">MANIFOLD</th><th colspan="2">CPS</th><th>FINAL<br>INJ</th><th colspan="6">Capacity Gap_TABLE</th></tr>'
    heads=['CPS','Manifold','RMT_TARGET','RMT_OE','WELL_CAPACITY','AGREED_TARGET','Maximum Manifold Capacity','Manifold Injection Rate','Maximum CPS Capacity','CPS Injection Rate','IIC','High Gap','Well Constraint to RMT+OE Target','MF Capacity Shortfall to Agreed Target','MF Capacity Shortfall to RMT+OE Target','CPS Capacity Shortfall to Agreed Target','CPS Capacity Shortfall to RMT+OE Target']
    top+='<tr>'+''.join('<th>'+x+'</th>' for x in heads)+'</tr>'
    body=''
    for cps,part in g.groupby('CPS',sort=False):
        part=part.reset_index(drop=True);n=len(part)
        for i,r in part.iterrows():
            line=cell(cps,n,'center',True) if i==0 else ''
            line+=''.join([cell(r.Manifold,kind='center',text=True),cell(r.RMT_TARGET),cell(r.RMT_OE),cell(r.WELL_CAPACITY),cell(r.AGREED_TARGET),cell(r.MF_CAPACITY),cell(r.MF_RATE)])
            if i==0:line+=''.join(cell(r[k],n) for k in ['CPS_CAPACITY','CPS_RATE','IIC'])
            line+=cell('HIGH' if r.WELL_GAP<-10 else '',kind='center',text=True)
            line+=''.join(cell(r[k],kind=heat(r[k])) for k in ['WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT'])
            if i==0:line+=''.join(cell(r[k],n,heat(r[k])) for k in ['CPS_GAP_AGREED','CPS_GAP_RMT'])
            body+='<tr'+(' class="end"' if i==n-1 else '')+'>'+line+'</tr>'
    vals=['TOTAL','',t['RMT_TARGET'],t['RMT_OE'],t['WELL_CAPACITY'],t['AGREED_TARGET'],t['MF_CAPACITY'],t['MF_RATE'],t['CPS_CAPACITY'],t['CPS_RATE'],t['IIC'],'',t['WELL_GAP'],t['MF_GAP_AGREED'],t['MF_GAP_RMT'],t['CPS_GAP_AGREED'],t['CPS_GAP_RMT']]
    body+='<tr class="total">'+''.join(cell(v,text=i in (0,1,11)) for i,v in enumerate(vals))+'</tr>'
    return css+'<h3>Gap analysis '+escape(label)+' — mbd</h3><div class="wrap"><table><thead>'+top+'</thead><tbody>'+body+'</tbody></table></div>'

def export_excel(g,wells,caps):
    wb=Workbook();ws=wb.active;ws.title='Capacity Gap TABLE'
    bands=[(1,2,''),(3,4,'RESERVOIR'),(5,6,'WELL'),(7,8,'MANIFOLD'),(9,10,'CPS'),(11,11,'FINAL_INJ'),(12,16,'Capacity Gap_TABLE')]
    for a,b,title in bands:
        if a!=b:ws.merge_cells(start_row=1,start_column=a,end_row=1,end_column=b)
        c=ws.cell(1,a,title);c.fill=PatternFill('solid',fgColor='DDE8F2');c.font=Font(bold=True,size=10);c.alignment=Alignment(horizontal='center')
    for j,h in enumerate(HEADERS,1):
        c=ws.cell(2,j,h);c.font=Font(bold=True,size=9);c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        c.fill=PatternFill('solid',fgColor='EAF0F6' if j<=11 else 'FFF0D0')
    ws.row_dimensions[2].height=75
    v=visible(g)
    for i,(_,r) in enumerate(v.iterrows(),3):
        for j,col in enumerate(DETAIL,1):
            value=r[col];cell=ws.cell(i,j,None if pd.isna(value) else (str(value) if j<=2 else float(value)))
            cell.alignment=Alignment(horizontal='center',vertical='center')
            if j>=12:cell.fill=PatternFill('solid',fgColor=gap_color(value))
            if j>2:cell.number_format='#,##0.0;[Red]-#,##0.0;0.0'
    for _,rows in g.groupby('CPS',sort=False).groups.items():
        indices=sorted(rows);first=indices[0]+3;last=indices[-1]+3
        if last>first:
            for j in [1,9,10,11,15,16]:
                ws.merge_cells(start_row=first,start_column=j,end_row=last,end_column=j)
                ws.cell(first,j).alignment=Alignment(horizontal='center',vertical='center')
    end=3+len(g);ws.cell(end,1,'TOTAL');ws.merge_cells(start_row=end,start_column=1,end_row=end,end_column=2)
    t=totals(g)
    for j,col in enumerate(DETAIL[2:],3):ws.cell(end,j,float(t[col]) if pd.notna(t[col]) else None)
    for cell in ws[end]:cell.fill=PatternFill('solid',fgColor='DDE8F2');cell.font=Font(bold=True)
    widths=[12,13,13,13,17,17,17,18,18,18,12,21,21,21,21,21]
    for j,width in enumerate(widths,1):ws.column_dimensions[get_column_letter(j)].width=width
    thin=Side(style='thin',color='303030')
    for row in ws:
        for cell in row:cell.border=Border(left=thin,right=thin,top=thin,bottom=thin)
    ws.freeze_panes='C3';ws.sheet_view.showGridLines=False
    for name,frame in [('Well Data',wells),('Capacity Inputs',caps)]:
        sh=wb.create_sheet(name);sh.append(list(frame.columns))
        for row in frame.itertuples(index=False,name=None):sh.append([None if pd.isna(x) else x for x in row])
        sh.freeze_panes='A2';sh.auto_filter.ref=sh.dimensions
        for cell in sh[1]:cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='24476B')
        for col in sh.columns:sh.column_dimensions[col[0].column_letter].width=20
    note=wb.create_sheet('Definitions')
    for text in ['All rates are mbd (thousand barrels per day). Input Summary and RMT well rates converted from bpd by dividing by 1000.','RMT_OE = Input Summary Reservoir Requirement + OE. WELL_CAPACITY = Well Constrained.','WELL_GAP = sum per well of min(0, Well Capacity - RMT_OE).','MF_RATE = min(sum agreed target, manifold maximum). Missing capacity = unconstrained, not zero.','CPS_RATE = min(sum manifold injection, CPS maximum). Missing capacity = unconstrained, not zero.','MF_GAP_AGREED = -max(0, sum agreed target - MF maximum). MF_GAP_RMT = -max(0, sum RMT_OE - MF maximum).','CPS gaps = -max(0, sum target for CPS - CPS maximum), calculated once per CPS.','IIC = CPS constrained injection.','CPS values are merged/displayed once per CPS; do not add them for each manifold.','Flying bricks is a sequential waterfall: RMT_OE → agreed target → manifold → CPS → IIC.','Well capacity is shown as a reference, not a sequential stage: well capacity can exceed RMT_OE.']:note.append([text])
    note.column_dimensions['A'].width=115
    output=io.BytesIO();wb.save(output);return output.getvalue()

def waterfall(g):
    t=totals(g)
    stages=[t['RMT_OE'],t['AGREED_TARGET'],t['MF_RATE'],t['CPS_RATE'],t['IIC']]
    changes=[stages[0]]+[stages[i]-stages[i-1] for i in range(1,len(stages)-1)]+[stages[-1]]
    fig=go.Figure(go.Waterfall(x=['RMT + OE','Agreed target','Manifold','CPS','Final IIC'],measure=['absolute','relative','relative','relative','total'],y=changes,text=[f'{stages[0]:,.1f}']+[f'{v:+,.1f}' for v in changes[1:-1]]+[f'{stages[-1]:,.1f}'],textposition='outside',decreasing={'marker':{'color':'#D65B4A'}},increasing={'marker':{'color':'#239A74'}},totals={'marker':{'color':'#27639B'}},connector={'line':{'color':'#A4B4C6'}}))
    fig.update_layout(template='plotly_white',title='Flying Bricks | Sequential injection delivery',yaxis_title='Injection (mbd)',height=470,margin=dict(t=70,b=40))
    return fig


def allocated_well_delivery(wells, gap):
    """Allocate shared MF/CPS delivery to wells without double counting.
    Proportional to agreed target within manifold and MF rate within CPS.
    These are diagnostic allocations, not approved per-reservoir IICs.
    """
    w=wells.copy()
    keys=['System','Facility Manifold']
    w['Well Gap mbd']=np.maximum(0,w.RMT_OE-w.WELL_CAPACITY)
    limits=gap.rename(columns={'CPS':'System','Manifold':'Facility Manifold'})
    w=w.merge(limits[keys+['MF_RATE','CPS_RATE']],on=keys,how='left',validate='many_to_one')
    w['MF allocation']=w['MF_RATE']*w['AGREED_TARGET']/w.groupby(keys)['AGREED_TARGET'].transform('sum').replace(0,np.nan)
    w['MF allocation']=w['MF allocation'].fillna(0)
    w['CPS allocation']=w['MF allocation']*w['CPS_RATE']/w.groupby('System')['MF allocation'].transform('sum').replace(0,np.nan)
    w['CPS allocation']=w['CPS allocation'].fillna(0)
    return w

def reservoir_stages(wells):
    return [float(wells.RMT_OE.sum()),float(wells.AGREED_TARGET.sum()),
            float(wells['MF allocation'].sum()),float(wells['CPS allocation'].sum()),
            float(wells['CPS allocation'].sum())]

def colored_treemap(wells,grouping,metric,threshold,area_basis,font,size):
    w=wells.copy()
    w['Gap mbd']=np.maximum(0,w.RMT_OE-w.WELL_CAPACITY)
    w['Agreed gap mbd']=np.maximum(0,w.RMT_OE-w.AGREED_TARGET)
    w['Gap %']=np.where(w.RMT_OE>0,100*w['Gap mbd']/w.RMT_OE,0)
    w['Shortfall']=w[metric]
    w['Severity']=np.select([w.Shortfall>=threshold,w.Shortfall>0],['High gap','Moderate gap'],default='No gap')
    w['Area']=np.maximum(w[area_basis],0.01)
    if grouping=='CPS → Reservoir → Well':path=['System','Reservoir','Well']
    elif grouping=='Reservoir → CPS → Well':path=['Reservoir','System','Well']
    else:path=['Reservoir','Well']
    # Build unique leaf identity even where well identifiers repeat across systems.
    w=w.groupby(path,as_index=False).agg({'Area':'sum','Shortfall':'sum','RMT_OE':'sum','WELL_CAPACITY':'sum','AGREED_TARGET':'sum'})
    w['Severity']=np.select([w.Shortfall>=threshold,w.Shortfall>0],['High gap','Moderate gap'],default='No gap')
    # Plotly's categorical color at leaves is kept; parents use mixed coloring.
    colors={'No gap':'#C8F7D0','Moderate gap':'#BBDFF7','High gap':'#FFA599'}
    fig=px.treemap(w,path=[px.Constant('IIC')]+path,values='Area',color='Severity',
                   color_discrete_map=colors,custom_data=['Shortfall','RMT_OE','WELL_CAPACITY','AGREED_TARGET'])
    fig.update_traces(textinfo='label',textfont={'size':size},
        hovertemplate='<b>%{label}</b><br>Area: %{value:,.1f} mbd<br>Gap: %{customdata[0]:,.1f} mbd<br>RMT+OE: %{customdata[1]:,.1f} mbd<br>Well capacity: %{customdata[2]:,.1f} mbd<br>Agreed: %{customdata[3]:,.1f} mbd<extra></extra>',
        marker={'line':{'width':1.5,'color':'white'}})
    fig.update_layout(template='plotly_white',height=950,margin=dict(t=30,l=5,r=5,b=5),font={'family':font,'size':size})
    return fig,w

def make_flying_bricks(stages, title, font='Arial', palette='Ocean', font_size=13):
    colors=PALETTES[palette]
    changes=[stages[0]]+[stages[i]-stages[i-1] for i in range(1,4)]+[stages[4]]
    fig=go.Figure(go.Waterfall(
        x=['RMT + OE','Agreed target','Manifold','CPS','Final IIC'],
        measure=['absolute','relative','relative','relative','total'],y=changes,
        text=[f'{stages[0]:,.1f}']+[f'{v:+,.1f}' for v in changes[1:4]]+[f'{stages[4]:,.1f}'],
        textposition='outside',decreasing={'marker':{'color':colors['loss']}},
        increasing={'marker':{'color':colors['gain']}},
        totals={'marker':{'color':colors['final']}},
        connector={'line':{'color':'#A4B4C6'}}))
    fig.update_layout(template='plotly_white',title=title,yaxis_title='Injection (mbd)',
                      font={'family':font,'size':font_size},height=510,margin=dict(t=80,b=50))
    return fig

PALETTES={
 'Ocean':{'loss':'#D65B4A','gain':'#239A74','final':'#27639B','heat':['#E3F2DD','#F6C445','#D15E25']},
 'Executive':{'loss':'#BB3E51','gain':'#16856F','final':'#263E63','heat':['#EDF5E6','#F2B84B','#B74B30']},
 'High contrast':{'loss':'#C62828','gain':'#007E48','final':'#173F9C','heat':['#D8F4DA','#FFC107','#B71C1C']},
}

def heatmap_data(wells,g,level):
    """Constraints are calculated at their physical level; no repeated CPS gaps."""
    w=wells.copy()
    w['Well constraint']=np.minimum(0,w.WELL_CAPACITY-w.RMT_OE)
    if level=='Well':
        out=w.groupby(['System','Facility Manifold','Well'],as_index=False)['Well constraint'].sum()
        out['Group']=out['System']+' / '+out['Facility Manifold']+' / '+out['Well']
        return out[['Group','Well constraint']]
    if level=='Manifold':
        out=g[['CPS','Manifold','WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT']].copy()
        out['Group']=out.CPS+' / '+out.Manifold
        return out.rename(columns={'WELL_GAP':'Well constraint','MF_GAP_AGREED':'MF gap vs Agreed','MF_GAP_RMT':'MF gap vs RMT+OE'})[['Group','Well constraint','MF gap vs Agreed','MF gap vs RMT+OE']]
    out=g.groupby('CPS',as_index=False).agg({'WELL_GAP':'sum','MF_GAP_AGREED':'sum','MF_GAP_RMT':'sum','CPS_GAP_AGREED':'first','CPS_GAP_RMT':'first'})
    return out.rename(columns={'CPS':'Group','WELL_GAP':'Well constraint','MF_GAP_AGREED':'MF gap vs Agreed','MF_GAP_RMT':'MF gap vs RMT+OE','CPS_GAP_AGREED':'CPS gap vs Agreed','CPS_GAP_RMT':'CPS gap vs RMT+OE'})

def draw_heatmap(wells,g,level,metric,top_n,threshold,palette,font,size):
    data=heatmap_data(wells,g,level)
    measures=[c for c in data if c!='Group']
    ranking=(-data[metric]).clip(lower=0)
    data=data.assign(_rank=ranking).sort_values('_rank',ascending=False)
    data=data[data._rank>=threshold].head(top_n)
    if data.empty:return None,None
    labels=data.Group.tolist()[::-1]
    z=(-data[measures].to_numpy(dtype=float))[::-1]
    z=np.maximum(z,0)
    maximum=float(np.nanmax(z)) if z.size else 0
    colors=PALETTES[palette]['heat']
    scale=[[0,colors[0]],[0.45,colors[1]],[1,colors[2]]]
    fig=go.Figure(go.Heatmap(x=measures,y=labels,z=z,colorscale=scale,zmin=0,
        zmax=max(1,maximum),colorbar={'title':'Gap (mbd)'},
        text=np.round(z,1),texttemplate='%{text:.1f}',textfont={'size':max(10,size-1)},
        hovertemplate='%{y}<br>%{x}<br>Shortfall: %{z:,.1f} mbd<extra></extra>'))
    fig.update_layout(template='plotly_white',title=f'{level} capacity-gap heatmap | largest {metric}',
        height=max(440,min(1350,130+len(data)*34)),font={'family':font,'size':size},
        margin=dict(l=30,r=30,t=70,b=80),yaxis={'automargin':True},xaxis={'side':'top','automargin':True})
    return fig,data.drop(columns='_rank')

with st.sidebar:
    st.header('📁 IIC workbook')
    uploaded=st.file_uploader('Upload one full IIC (.xlsx)',type=['xlsx'])
    st.caption('Facility capacities come from IIC Decision-Revised. Rates in that sheet are assumed mbd.')
    st.divider()
    st.subheader('🎨 Appearance')
    chart_font=st.selectbox('Font', ['Arial','Verdana','Tahoma','Georgia','Trebuchet MS'],index=0)
    chart_font_size=st.slider('Chart font size',10,20,13)
    palette=st.selectbox('Colour palette',list(PALETTES),index=0)
    st.caption('Font and palette apply to new charts and HTML Gap Table.')
if uploaded is None:
    st.info('Upload a full IIC workbook containing Input Summary, RMT and IIC Decision-Revised sheets.');st.stop()
try:wells,caps=load_iic(uploaded.getvalue())
except Exception as e:st.error(f'Unable to read IIC workbook: {e}');st.stop()
with st.sidebar:
    st.subheader('Facility capacities (editable)')
    caps=st.data_editor(caps,num_rows='dynamic',hide_index=True,use_container_width=True)
    for col in ['MF Capacity','CPS Capacity']:caps[col]=pd.to_numeric(caps[col],errors='coerce')
    st.caption('Blank capacities mean no limit supplied, NOT zero. Fill any missing values before relying on bottleneck conclusions.')
with st.expander('Filters',expanded=False):
    a,b,c=st.columns(3)
    reservoirs=a.multiselect('Reservoir',sorted(wells.Reservoir.dropna().unique()))
    systems=b.multiselect('CPS / System',sorted(wells.System.dropna().unique()))
    mfs=c.multiselect('Manifold',sorted(wells['Facility Manifold'].dropna().unique()))
filtered=wells.copy()
if reservoirs:filtered=filtered[filtered.Reservoir.isin(reservoirs)]
if systems:filtered=filtered[filtered.System.isin(systems)]
if mfs:filtered=filtered[filtered['Facility Manifold'].isin(mfs)]
if filtered.empty:st.warning('No wells match the filters.');st.stop()
g=build_gap(filtered,caps);t=totals(g)
if reservoirs or systems or mfs:st.warning('Filters show the selected wells against full facility limits. For true facility bottlenecks and full IIC totals, clear all filters.')
if g.MF_CAPACITY.isna().any() or g.CPS_CAPACITY.isna().any():st.warning('Missing facility capacity limits detected. Those constraints are treated as unbounded; review the editable inputs.')
for col,(name,value) in zip(st.columns(5),[('RMT + OE',t['RMT_OE']),('Well capacity',t['WELL_CAPACITY']),('Agreed target',t['AGREED_TARGET']),('After manifold',t['MF_RATE']),('Final IIC',t['IIC'])]):col.metric(name,f'{value:,.1f} mbd')
tab1,tab2,tab3,tab4,tab5,tab6=st.tabs(['📋 Capacity Gap TABLE','🧱 Flying Bricks','📊 Bottleneck Explorer','🔎 Well Explorer','🔥 Gap Heatmap','🟩 Well Treemap'])
with tab1:
    st.subheader('Capacity Gap TABLE')
    st.caption('Grouped CPS rows, negative constraint values and traffic-light colours. Download Excel for merged headers and cells.')
    date_label=st.text_input('Gap analysis date',value='2027-12-31')
    html=html_gap(g,date_label,chart_font,palette,chart_font_size)
    components.html(html,height=min(1100,180+len(g)*38),scrolling=True)
    st.download_button('⬇ Download HTML Gap Table',html,file_name='IIC_Gap_Table.html',mime='text/html')
    st.download_button('⬇ Download formatted Gap TABLE (Excel)',export_excel(g,filtered,caps),file_name='IIC_Capacity_Gap_TABLE.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    st.caption('CPS capacity, CPS injection and CPS gap values appear once per CPS, not on every manifold row. Gaps are negative; zero means no shortfall.')
with tab2:
    st.subheader('Flying Bricks by system or manifold')
    level=st.radio('Display Flying Bricks for',['All IIC','CPS','Manifold','Reservoir'],horizontal=True,key='brick_level')
    if level=='All IIC':
        brick_g=g
        title='Flying Bricks | All selected IIC'
        allocated=t['IIC']
    elif level=='CPS':
        cps_choice=st.selectbox('Choose CPS',g.CPS.drop_duplicates().tolist(),key='brick_cps')
        brick_g=g[g.CPS==cps_choice]
        title=f'Flying Bricks | {cps_choice}'
        allocated=float(brick_g.IIC.iloc[0])
    elif level=='Reservoir':
        reservoir_choice=st.selectbox('Choose reservoir',sorted(filtered.Reservoir.dropna().unique()),key='brick_reservoir')
        alloc=allocated_well_delivery(filtered,g)
        reservoir_wells=alloc[alloc.Reservoir==reservoir_choice]
        stages=reservoir_stages(reservoir_wells)
        brick_g=None
        title=f'Flying Bricks | {reservoir_choice}'
        allocated=stages[-1]
        st.caption('Reservoir MF/CPS delivery is allocated proportionally from shared facilities. This is an analytical attribution, not a separately approved reservoir IIC.')
    else:
        choices=(g.CPS+' / '+g.Manifold).tolist()
        choice=st.selectbox('Choose manifold',choices,key='brick_mf')
        brick_g=g[(g.CPS+' / '+g.Manifold)==choice]
        title=f'Flying Bricks | {choice}'
        # A CPS limit is shared across manifolds. Proportional allocation avoids applying
        # the entire CPS limit to each manifold and avoids double-counting.
        cps_id=brick_g.CPS.iloc[0]
        all_mf=g[g.CPS==cps_id]
        total_mf=float(all_mf.MF_RATE.sum())
        allocated=float(brick_g.MF_RATE.iloc[0])*float(all_mf.CPS_RATE.iloc[0])/total_mf if total_mf>0 else 0.0
        st.caption('For an individual manifold, CPS-constrained injection is allocated proportionally to its manifold injection rate within the CPS. This is an analytical allocation, not a separate approved IIC.')
    if level=='Reservoir':
        rmt,agreed,mf,allocated,_=stages
        well_capacity=float(reservoir_wells.WELL_CAPACITY.sum())
    else:
        rmt=float(brick_g.RMT_OE.sum());agreed=float(brick_g.AGREED_TARGET.sum());mf=float(brick_g.MF_RATE.sum())
        well_capacity=float(brick_g.WELL_CAPACITY.sum())
        stages=[rmt,agreed,mf,allocated,allocated]
    st.plotly_chart(make_flying_bricks(stages,title,chart_font,palette,chart_font_size),use_container_width=True)
    st.info(f'Well capacity: {well_capacity:,.1f} mbd | RMT + OE: {rmt:,.1f} | Agreed: {agreed:,.1f} | Manifold: {mf:,.1f} | Final IIC: {allocated:,.1f} mbd')
    st.caption('The well-capacity reference is shown below, not as a sequential waterfall loss.')
    fig=go.Figure(go.Bar(x=['RMT + OE','Well capacity','Agreed target','MF constrained','CPS constrained','Final IIC'],
        y=[rmt,well_capacity,agreed,mf,allocated,allocated],
        marker_color=['#3A75A8','#69A6C9','#2A987E','#E6A94A','#D2783B',PALETTES[palette]['final']],
        texttemplate='%{y:,.1f}',textposition='outside'))
    fig.update_layout(template='plotly_white',title='Capacity chain and well-capacity reference',yaxis_title='mbd',height=420,font={'family':chart_font,'size':chart_font_size})
    st.plotly_chart(fig,use_container_width=True)
with tab3:
    st.subheader('Where are the bottlenecks?')
    basis=st.radio('Constraint benchmark',['RMT + OE','Agreed target'],horizontal=True)
    mf_col='MF_GAP_RMT' if basis=='RMT + OE' else 'MF_GAP_AGREED'
    cps_col='CPS_GAP_RMT' if basis=='RMT + OE' else 'CPS_GAP_AGREED'
    mf_plot=g[['CPS','Manifold',mf_col]].copy();mf_plot['Shortfall']=-mf_plot[mf_col]
    mf_plot['Group']=mf_plot.CPS+' / '+mf_plot.Manifold
    mf_plot=mf_plot.sort_values('Shortfall',ascending=False)
    st.plotly_chart(px.bar(mf_plot,x='Group',y='Shortfall',color='CPS',title=f'Manifold capacity shortfall vs {basis}',template='plotly_white'),use_container_width=True)
    cps_plot=g.drop_duplicates('CPS')[['CPS',cps_col]].copy();cps_plot['Shortfall']=-cps_plot[cps_col]
    st.plotly_chart(px.bar(cps_plot,x='CPS',y='Shortfall',title=f'CPS capacity shortfall vs {basis}',template='plotly_white',color='Shortfall',color_continuous_scale='OrRd'),use_container_width=True)
    st.markdown('#### Priority manifold gaps')
    st.dataframe(mf_plot[mf_plot.Shortfall>0][['CPS','Manifold','Shortfall']].head(20),hide_index=True,use_container_width=True)
    st.caption('These are diagnostic gaps to the selected target, not additive losses in the sequential Flying Bricks chart. Well-level constraints and facility constraints can overlap.')
with tab4:
    st.subheader('Well-by-well capacity and target')
    filtered['Well Gap']=np.minimum(0,filtered.WELL_CAPACITY-filtered.RMT_OE)
    well=st.selectbox('Choose a well',sorted(filtered.Well.unique()))
    st.dataframe(filtered[filtered.Well==well],hide_index=True,use_container_width=True)
    st.dataframe(filtered.sort_values('Well Gap').head(30)[['Well','Reservoir','System','Facility Manifold','RMT_OE','WELL_CAPACITY','AGREED_TARGET','Well Gap']],hide_index=True,use_container_width=True)
with tab5:
    st.subheader('🔥 Capacity Gap Heatmap')
    st.caption('Interactive gap severity by CPS, manifold or individual well. Darker cells indicate larger shortfalls in mbd. CPS constraints are not duplicated across manifolds.')
    h1,h2,h3=st.columns([1,1,1])
    hlevel=h1.selectbox('Heatmap level',['CPS','Manifold','Well'],key='heat_level')
    metrics=[c for c in heatmap_data(filtered,g,hlevel).columns if c!='Group']
    default=next((i for i,c in enumerate(metrics) if 'RMT+OE' in c),0)
    hmetric=h2.selectbox('Rank by gap',metrics,index=default,key='heat_metric')
    htop=h3.slider('Maximum rows',5,150,40,5,key='heat_rows')
    threshold=st.number_input('Minimum shortfall to include (mbd)',min_value=0.0,max_value=10000.0,value=0.1,step=1.0,key='heat_threshold')
    heat_fig,heat_data=draw_heatmap(filtered,g,hlevel,hmetric,htop,threshold,palette,chart_font,chart_font_size)
    if heat_fig is None:st.info('No groups exceed the selected shortfall threshold. Lower the threshold to include zero-gap groups.')
    else:
        st.plotly_chart(heat_fig,use_container_width=True)
        st.markdown('#### Ranked gap table')
        st.dataframe(heat_data.style.format({c:'{:,.1f}' for c in heat_data if c!='Group'}),use_container_width=True,hide_index=True,height=380)
        st.download_button('⬇ Download heatmap data (CSV)',heat_data.to_csv(index=False).encode('utf-8-sig'),file_name=f'IIC_{hlevel}_heatmap.csv',mime='text/csv')
    st.caption('Well gaps are summed per well. Manifold gaps are assessed per manifold. CPS gaps are assessed once per CPS. Different constraint columns may overlap and should not be summed together.')
with tab6:
    st.subheader('🟩 Well Capacity Gap Treemap')
    st.caption('Colour-coded well blocks grouped by CPS and reservoir, similar to the reference. Hover over a block for actual IIC rates and gap. Well/reservoir labels are from Input Summary.')
    a,b,c=st.columns(3)
    hierarchy=a.selectbox('Treemap hierarchy',['CPS → Reservoir → Well','Reservoir → CPS → Well','Reservoir → Well'],key='tree_hierarchy')
    gap_measure=b.selectbox('Colour based on',['Gap mbd','Agreed gap mbd','Gap %'],key='tree_measure')
    area_basis=c.selectbox('Block size based on',['RMT_OE','WELL_CAPACITY','AGREED_TARGET'],key='tree_area')
    threshold=st.number_input('High gap threshold (mbd or %, depending on selected measure)',min_value=0.01,value=2.0,step=0.5,key='tree_threshold')
    selected_reservoirs=st.multiselect('Show reservoirs',sorted(filtered.Reservoir.dropna().unique()),key='tree_reservoirs')
    tree_wells=filtered if not selected_reservoirs else filtered[filtered.Reservoir.isin(selected_reservoirs)]
    fig,tree_data=colored_treemap(tree_wells,hierarchy,gap_measure,threshold,area_basis,chart_font,chart_font_size)
    st.plotly_chart(fig,use_container_width=True)
    st.caption('Green: no shortfall. Blue: shortfall below threshold. Red: shortfall at or above threshold. Block area is the selected rate, not the gap; the same well may appear in multiple reservoir groups if present in source data.')
    st.download_button('⬇ Download treemap data (CSV)',tree_data.to_csv(index=False).encode('utf-8-sig'),file_name='IIC_reservoir_treemap.csv',mime='text/csv')

with st.expander('Calculation rules and interpretation'):
    st.markdown('''
- **Input:** `Input Summary` row 4, columns A:I. RMT target is read from `RMT` if available. Well rates are converted from bpd to mbd.
- **RMT + OE:** `Reservoir Requirement + OE` from the uploaded workbook; **well capacity:** `Well Constrained`, not the technical rate.
- **Well constraint:** `sum(min(0, Well Capacity − RMT+OE))` at well level.
- **Manifold injection:** `min(sum(Agreed Target), MF capacity)`; manifold gaps are `−max(0, sum(target) − MF capacity)`.
- **CPS injection / Final IIC:** `min(sum(manifold injection), CPS capacity)`; CPS gaps use the total target for the CPS and its capacity.
- **PWRI:** separated into `PWRI1` with source CPS mapping for manifold rows.
- **Flying Bricks:** sequential reduction from RMT + OE to Agreed, manifold, CPS, Final IIC. The separate well capacity bar is informational because capacity is not itself a sequential injected rate.
- **Missing capacity:** unconstrained, flagged, never invented.
- **Filtered view:** is a partial-well sensitivity against the full facility limits, not a full-system bottleneck result.
''')
