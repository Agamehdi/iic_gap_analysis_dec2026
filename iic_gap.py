"""IIC Capacity Gap Studio. Single workbook, optional mapping and panel outlines."""
import io, re, zipfile
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from html import escape
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
st.set_page_config(page_title='IIC Capacity Gap Studio',page_icon='💧',layout='wide')
st.title('💧 IIC Capacity & Injection Surveillance')
st.caption('Integrated IIC dashboard  |  Well → Manifold → CPS  |  Rates in mbd')
GROUPS=[(17,19,'CPS1'),(20,21,'CPS2'),(22,23,'CPS3'),(24,26,'CPS4'),(27,31,'CPS5'),(33,34,'CPS6'),(35,38,'CPS7'),(44,46,'PWRI1')]
DETAIL=['CPS','Manifold','RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','MF_CAPACITY','MF_RATE','CPS_CAPACITY','CPS_RATE','IIC','WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT','CPS_GAP_AGREED','CPS_GAP_RMT']
PALETTES={'Bold':('#ED6854','#245F98'),'Ocean':('#DB5E4C','#174E83'),'Vivid':('#FF694B','#244CC6')}
SCALES={'Green → Yellow → Red':[[0,'#C9F8CD'],[.4,'#F7E17B'],[.7,'#F49C55'],[1,'#B1122A']],'Rainbow':'Turbo','Reds':'Reds','Viridis':'Viridis','Blue → Red':'RdBu_r'}
def cps_name(x):
 s=str(x).upper().replace(' ','').replace('-','');m=re.search(r'CPS0*(\d+)',s)
 return 'CPS'+str(int(m.group(1))) if m else s
def mf_name(x):
 s=str(x).upper().strip()
 if 'PWRI' in s or '/PM' in s:return 'PWRI'
 if 'STATION' in s or '/SM' in s or s=='SM':return 'SM'
 m=re.search(r'FM\s*0*(\d+)',s)
 return 'FM'+m.group(1).zfill(2) if m else s
def well_key(x):
 # IMPORTANT: RU (South) and R (North) are different well namespaces.
 # Never collapse RU-XXX into R-XXX: the same number may exist in both fields.
 s=re.sub(r'\s+', '', str(x).upper().strip()).replace('–','-').replace('—','-')
 m=re.fullmatch(r'(RU|R)-?0*(\d+)([A-Z]*)',s)
 return f'{m.group(1)}-{int(m.group(2))}{m.group(3)}' if m else s

def well_region(x):
 key=well_key(x)
 if re.fullmatch(r'RU-\d+[A-Z]*',key):return 'South'
 if re.fullmatch(r'R-\d+[A-Z]*',key):return 'North'
 return None
@st.cache_data(show_spinner=False)
def load_iic(blob):
 x=pd.ExcelFile(io.BytesIO(blob),engine='openpyxl')
 if 'Input Summary' not in x.sheet_names:raise ValueError('Input Summary sheet missing')
 d=pd.read_excel(x,sheet_name='Input Summary',header=3,usecols='A:I')
 d.columns=['Well','Status','Reservoir','CPS','Manifold','RMT_OE','Well Constrained','Well Technical','AGREED_TARGET']
 d=d[d.Well.notna()&d.Reservoir.notna()].copy();d.Well=d.Well.astype(str).str.strip().str.upper()
 # Standardise reservoir labels without changing their meaning or assignments.
 d['Reservoir']=d.Reservoir.astype(str).str.strip().str.replace(r'\s+',' ',regex=True)
 d.CPS=d.CPS.map(cps_name);d.Manifold=d.Manifold.map(mf_name)
 d.Status=d.Status.fillna('Unknown').astype(str)
 for k in ['RMT_OE','Well Constrained','Well Technical','AGREED_TARGET']:d[k]=pd.to_numeric(d[k],errors='coerce').fillna(0)/1000
 d['WELL_CAPACITY']=d['Well Constrained'];d['System']=np.where(d.Manifold.eq('PWRI'),'PWRI1',d.CPS)
 d['Facility Manifold']=np.where(d.Manifold.eq('PWRI'),d.CPS+'_SM',d.Manifold)
 caps=[]
 if 'IIC Decision-Revised' in x.sheet_names:
  ws=pd.read_excel(x,sheet_name='IIC Decision-Revised',header=None)
  for start,end,cps in GROUPS:
   for row in range(start,end+1):
    if row>len(ws):continue
    z=ws.iloc[row-1];mf=mf_name(z.iloc[13]) if len(z)>13 and pd.notna(z.iloc[13]) else ''
    if not mf or mf=='NAN':continue
    if cps=='PWRI1':mf='CPS'+str([1,4,5][row-44])+'_SM'
    caps.append({'CPS':cps,'Manifold':mf,'MF Capacity':pd.to_numeric(z.iloc[15],errors='coerce') if len(z)>15 else np.nan,'CPS Capacity':pd.to_numeric(z.iloc[10],errors='coerce') if row==start and len(z)>10 else np.nan})
 return d,pd.DataFrame(caps,columns=['CPS','Manifold','MF Capacity','CPS Capacity'])
def add_targets(w,north,south):
 d=w.copy();f=np.where(d.CPS.isin(['CPS6','CPS7']),south,north);d['RMT_TARGET']=d.RMT_OE*f;d['RMT']=d.RMT_OE*f;return d
def gap_table(w,caps,basis='RMT_OE'):
 """basis = demand column the 'to RMT' gaps are measured against: 'RMT_OE' or 'RMT' (RMT Net = RMT_TARGET).
 Column names (WELL_GAP, MF_GAP_RMT, CPS_GAP_RMT) are kept so every other tab keeps working."""
 d=w.copy();d['DEMAND']=d[basis]
 m=d.groupby(['System','Facility Manifold'],as_index=False).agg(RMT_OE=('RMT_OE','sum'),RMT=('RMT','sum'),RMT_TARGET=('RMT_TARGET','sum'),DEMAND=('DEMAND','sum'),WELL_CAPACITY=('WELL_CAPACITY','sum'),AGREED_TARGET=('AGREED_TARGET','sum')).rename(columns={'System':'CPS','Facility Manifold':'Manifold'})
 # Gap 1 (wells) = Agreed target − demand basis, per manifold. Not clipped, so the column total
 # reconciles exactly with the Gap Bridge: demand − Agreed. Positive = agreed above demand.
 m['WELL_GAP']=m.AGREED_TARGET-m.DEMAND+0.0
 lim=caps.groupby(['CPS','Manifold'],as_index=False).agg({'MF Capacity':'max','CPS Capacity':'max'}) if len(caps) else pd.DataFrame(columns=['CPS','Manifold','MF Capacity','CPS Capacity'])
 m=m.merge(lim,on=['CPS','Manifold'],how='left',validate='one_to_one').rename(columns={'MF Capacity':'MF_CAPACITY','CPS Capacity':'CPS_CAPACITY'})
 # "+0.0" turns IEEE negative zero (-0.0) into 0.0, so tables never show "-0.0".
 m['MF_RATE']=np.minimum(m.AGREED_TARGET,m.MF_CAPACITY.fillna(np.inf));m['MF_GAP_AGREED']=-np.maximum(0,m.AGREED_TARGET-m.MF_CAPACITY.fillna(np.inf))+0.0;m['MF_GAP_RMT']=-np.maximum(0,m.DEMAND-m.MF_CAPACITY.fillna(np.inf))+0.0
 c=m.groupby('CPS',as_index=False).agg(available=('MF_RATE','sum'),agreed=('AGREED_TARGET','sum'),target=('DEMAND','sum'))
 c=c.merge(lim.groupby('CPS',as_index=False)['CPS Capacity'].max().rename(columns={'CPS Capacity':'CPS_CAPACITY'}),on='CPS',how='left')
 c['CPS_RATE']=np.minimum(c.available,c.CPS_CAPACITY.fillna(np.inf));c['CPS_GAP_AGREED']=-np.maximum(0,c.agreed-c.CPS_CAPACITY.fillna(np.inf))+0.0;c['CPS_GAP_RMT']=-np.maximum(0,c.target-c.CPS_CAPACITY.fillna(np.inf))+0.0
 m=m.drop(columns='CPS_CAPACITY').merge(c[['CPS','CPS_CAPACITY','CPS_RATE','CPS_GAP_AGREED','CPS_GAP_RMT']],on='CPS',how='left');m['IIC']=m.CPS_RATE
 order={name:i for i,(_,_,name) in enumerate(GROUPS)};m['_order']=m.CPS.map(order).fillna(100)
 return m.sort_values(['_order','Manifold']).drop(columns='_order').reset_index(drop=True)
def total(g):
 c=g.drop_duplicates('CPS');a={k:float(g[k].sum()) for k in ['RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','MF_RATE','WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT']}
 a.update({k:float(c[k].sum()) for k in ['CPS_RATE','IIC','CPS_GAP_AGREED','CPS_GAP_RMT']});a['MF_CAPACITY']=g.MF_CAPACITY.sum(min_count=1);a['CPS_CAPACITY']=c.CPS_CAPACITY.sum(min_count=1);return a
def visible(g):
 v=g[DETAIL].copy();dup=v.CPS.duplicated()
 for k in ['CPS_CAPACITY','CPS_RATE','IIC','CPS_GAP_AGREED','CPS_GAP_RMT']:v.loc[dup,k]=np.nan
 v.loc[dup,'CPS']='';return v
def heat(v):
 if pd.isna(v):return '#FFFFFF'
 if v<=-25:return '#C46232'
 if v<=-8:return '#F2C55D'
 return '#E4F0DD'
GAP_COLS=['WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT','CPS_GAP_AGREED','CPS_GAP_RMT']
def basis_names(basis):
 """basis: 'RMT_OE' or 'RMT Net' -> (short label, demand column in the gap table)."""
 return ('RMT Net','RMT_TARGET') if basis=='RMT Net' else ('RMT+OE','RMT_OE')
def gap_severity(v):
 """(bar colour, css class) for a negative gap; None when there is no gap."""
 if pd.isna(v) or v>-0.05:return None
 if v<=-25:return ('#D64541','high')
 if v<=-8:return ('#F0A23B','med')
 return ('#F5D271','low')
def html_gap(g,label,font,size,basis='RMT_OE'):
 bl,dcol=basis_names(basis);t=total(g)
 mx={k:max(1e-6,float((-g[k]).clip(lower=0).max())) for k in GAP_COLS}
 def num(v):
  if pd.isna(v):return '<span class="na">–</span>'
  if abs(v)<.05:return '<span class="zero">0.0</span>'
  return f'{v:,.1f}'
 def td(v,cls='',span=1,raw=None):
  return '<td'+(f' rowspan="{span}"' if span>1 else '')+(f' class="{cls}"' if cls else '')+'>'+(raw if raw is not None else num(v))+'</td>'
 def gtd(v,k,span=1,cls=''):
  s=gap_severity(v)
  if not s:
   if pd.notna(v) and v>=.05:return td(None,('gap pos '+cls).strip(),span,f'+{v:,.1f}')
   return td(v,('gap '+cls).strip(),span)
  col,lvl=s;p=min(100,100*abs(v)/mx[k])
  return '<td'+(f' rowspan="{span}"' if span>1 else '')+f' class="gap {lvl} {cls}" style="background:linear-gradient(to left,{col}66 {p:.0f}%,transparent {p:.0f}%)">{num(v)}</td>'
 tag='<span class="tag">Δ basis</span>'
 groups=[('',2,'g0'),('RESERVOIR DEMAND',2,'gres'),('WELL',2,'gwell'),('MANIFOLD',2,'gmf'),('CPS',2,'gcps'),('FINAL',1,'gfin'),(f'CAPACITY GAP &nbsp;·&nbsp; Δ vs {bl}',6,'ggap')]
 cols=[('CPS','c0 l'),('Manifold','c0 l'),
  ('RMT Net<small>RMT_TARGET</small>'+(tag if dcol=='RMT_TARGET' else ''),'cres sep'+(' basis' if dcol=='RMT_TARGET' else '')),
  ('RMT + OE<small>RMT_OE</small>'+(tag if dcol=='RMT_OE' else ''),'cres'+(' basis' if dcol=='RMT_OE' else '')),
  ('Well<br>capacity','cwell sep'),('Agreed<br>target','cwell'),('Max manifold<br>capacity','cmf sep'),('Manifold<br>inj. rate','cmf'),
  ('Max CPS<br>capacity','ccps sep'),('CPS<br>inj. rate','ccps'),('IIC','cfin sep'),('High<br>gap','cgap sep'),
  (f'Well gap<br>Agreed − {bl}','cgap'),('MF shortfall<br>to Agreed','cgap'),(f'MF shortfall<br>to {bl}','cgap'),('CPS shortfall<br>to Agreed','cgap'),(f'CPS shortfall<br>to {bl}','cgap')]
 head='<tr class="grp">'+''.join(f'<th colspan="{n}" class="{c}">{x}</th>' for x,n,c in groups)+'</tr>'
 head+='<tr class="cols">'+''.join(f'<th class="{c}">{x}</th>' for x,c in cols)+'</tr>'
 b=lambda k:' basis' if k==dcol else ''
 rows=''
 for ci,(cps,part) in enumerate(g.groupby('CPS',sort=False)):
  n=len(part)
  for i,(_,r) in enumerate(part.iterrows()):
   line=td(None,'cps l',n,escape(str(cps))) if i==0 else ''
   line+=td(None,'mf l',raw=escape(str(r.Manifold)))
   line+=td(r.RMT_TARGET,'sep'+b('RMT_TARGET'))+td(r.RMT_OE,b('RMT_OE').strip())
   line+=td(r.WELL_CAPACITY,'sep')+td(r.AGREED_TARGET)+td(r.MF_CAPACITY,'sep cap')+td(r.MF_RATE)
   if i==0:line+=td(r.CPS_CAPACITY,'sep cap grpc',n)+td(r.CPS_RATE,'grpc',n)+td(r.IIC,'sep iic grpc',n)
   line+=td(None,'sep ctr',raw='<span class="badge">HIGH</span>' if r.WELL_GAP<-10 else '')
   line+=gtd(r.WELL_GAP,'WELL_GAP')+gtd(r.MF_GAP_AGREED,'MF_GAP_AGREED')+gtd(r.MF_GAP_RMT,'MF_GAP_RMT')
   if i==0:line+=gtd(r.CPS_GAP_AGREED,'CPS_GAP_AGREED',n,'grpc')+gtd(r.CPS_GAP_RMT,'CPS_GAP_RMT',n,'grpc')
   rows+='<tr class="'+('alt ' if ci%2 else '')+('end' if i==n-1 else '')+'">'+line+'</tr>'
 tv=['TOTAL','',t['RMT_TARGET'],t['RMT_OE'],t['WELL_CAPACITY'],t['AGREED_TARGET'],t['MF_CAPACITY'],t['MF_RATE'],t['CPS_CAPACITY'],t['CPS_RATE'],t['IIC'],'',t['WELL_GAP'],t['MF_GAP_AGREED'],t['MF_GAP_RMT'],t['CPS_GAP_AGREED'],t['CPS_GAP_RMT']]
 rows+='<tr class="total">'+''.join(td(None,'l',raw=v) if i in (0,1,11) else td(v,('sep' if i in (2,4,6,8,10) else '')+(' tg' if i>=12 else '')) for i,v in enumerate(tv))+'</tr>'
 demand=t[dcol];final=t['IIC'];gap=demand-final;pct=100*gap/demand if demand else 0
 kpis=[(f'{bl} demand',f'{demand:,.1f}','mbd · Δ basis'),('Agreed target',f'{t["AGREED_TARGET"]:,.1f}',f'{100*t["AGREED_TARGET"]/demand if demand else 0:.1f}% of {bl}'),
  ('Final IIC',f'{final:,.1f}',f'{100*final/demand if demand else 0:.1f}% of {bl}'),('Total gap to IIC',f'{gap:,.1f}',f'{pct:.1f}% of {bl}'),
  (f'Well gap (Agreed − {bl})',f'{t["WELL_GAP"]:,.1f}','= Gap 1 in Gap Bridge'),(f'CPS shortfall vs {bl}',f'{t["CPS_GAP_RMT"]:,.1f}','each CPS counted once')]
 kp='<div class="kpis">'+''.join(f'<div class="kpi{" warn" if j==3 else ""}"><div class="l">{a}</div><div class="v">{v}</div><div class="s">{s}</div></div>' for j,(a,v,s) in enumerate(kpis))+'</div>'
 legend=('<div class="legend"><span><i style="background:#F5D27199"></i>Low (&lt; 8)</span><span><i style="background:#F0A23B99"></i>Medium (8–25)</span>'
  '<span><i style="background:#D6454199"></i>High (≥ 25 mbd)</span><span><span class="badge">HIGH</span> well gap &gt; 10 mbd · green + = agreed above demand</span>'
  f'<span class="note">Bar length = gap relative to the largest in its column. Gaps are capacity − {bl}; Agreed columns do not depend on the basis.</span></div>')
 css=f'''<style>
*{{box-sizing:border-box}}body{{margin:0;font-family:{font},'Segoe UI',sans-serif;font-size:{size}px;color:#1C2B3A;background:#fff}}
.card{{border:1px solid #D9E2EC;border-radius:14px;overflow:hidden;box-shadow:0 4px 18px rgba(20,50,80,.08);margin:4px}}
.hdr{{display:flex;justify-content:space-between;align-items:center;gap:12px;padding:14px 20px;background:linear-gradient(100deg,#12304D,#1F5A8A);color:#fff}}
.hdr h3{{margin:0;font-size:1.3em;font-weight:700;letter-spacing:.01em}}.hdr .sub{{opacity:.75;font-size:.85em;margin-top:2px}}
.pill{{background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.3);padding:5px 12px;border-radius:999px;font-size:.85em;white-space:nowrap}}.pill b{{color:#FFD58A}}
.kpis{{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:10px;padding:14px 20px;background:#F5F8FB;border-bottom:1px solid #E1E8EF}}
.kpi{{background:#fff;border:1px solid #E1E8EF;border-left:4px solid #2F6FB5;border-radius:10px;padding:9px 12px}}.kpi.warn{{border-left-color:#D64541}}
.kpi .l{{font-size:.72em;text-transform:uppercase;letter-spacing:.06em;color:#5C6E80}}.kpi .v{{font-size:1.45em;font-weight:700;color:#12304D;font-variant-numeric:tabular-nums}}.kpi.warn .v{{color:#B5302C}}.kpi .s{{font-size:.75em;color:#7A8A9A}}
.wrap{{overflow:auto;max-height:calc(100vh - 230px);min-height:300px}}
table{{border-collapse:separate;border-spacing:0;width:100%;min-width:1550px;font-variant-numeric:tabular-nums}}
th{{position:sticky;z-index:3;font-weight:600;text-align:center;padding:6px 8px}}
tr.grp th{{top:0;height:30px;color:#fff;font-size:.78em;letter-spacing:.09em}}
tr.cols th{{top:30px;font-size:.8em;line-height:1.25;color:#22384F;border-bottom:2px solid #B9C8D8;vertical-align:bottom;padding:8px 8px}}
th small{{display:block;font-size:.8em;font-weight:400;color:#6A7D90}}
.g0{{background:#12304D}}.gres{{background:#2F6FB5}}.gwell{{background:#13817F}}.gmf{{background:#6A54A0}}.gcps{{background:#2E4790}}.gfin{{background:#0E9A6E}}.ggap{{background:#B5402F}}
.c0{{background:#E9EEF4}}.cres{{background:#E6EFF9}}.cwell{{background:#E3F2F1}}.cmf{{background:#EEEAF6}}.ccps{{background:#E7EBF6}}.cfin{{background:#E2F4EC}}.cgap{{background:#FBEAE6}}
th.basis{{background:#FFF1CC;color:#5A4000}}.tag{{display:block;margin:4px auto 0;width:max-content;font-size:.72em;font-weight:700;color:#fff;background:#E0A100;border-radius:999px;padding:1px 7px}}
td{{padding:7px 10px;text-align:right;border-bottom:1px solid #E6ECF2;white-space:nowrap}}
td.l{{text-align:left}}td.ctr{{text-align:center}}.sep{{border-left:2px solid #D3DEE9}}
tr.alt td{{background-color:#FAFCFE}}tr.end td{{border-bottom:2px solid #9FB3C8}}
tbody tr:hover td:not(.grpc){{background-color:#EEF5FC}}
td.cps{{font-weight:700;color:#12304D;background:#F1F5F9!important;border-left:4px solid #2F6FB5;vertical-align:middle}}
td.mf{{font-weight:600;color:#3A4E63}}td.grpc{{vertical-align:middle;background-color:#FBFCFD}}
td.basis{{background-color:#FFF8E5!important;font-weight:600}}td.iic{{font-weight:700;color:#0B7A55;background-color:#F0FAF5!important}}td.cap{{color:#55687B}}
td.gap{{font-weight:500}}td.gap.pos{{color:#0B7A55}}td.gap.low{{color:#6E5600}}td.gap.med{{color:#7A3E00;font-weight:600}}td.gap.high{{color:#8F1712;font-weight:700}}
.zero{{color:#A9B6C3}}.na{{color:#C3CDD7}}
.badge{{display:inline-block;background:#D64541;color:#fff;font-size:.72em;font-weight:700;letter-spacing:.06em;padding:2px 8px;border-radius:999px}}
tr.total td{{position:sticky;bottom:0;z-index:2;background:#12304D!important;color:#fff;font-weight:700;border-top:2px solid #0A1E31;padding:10px}}tr.total td.tg{{color:#FFB3A6}}tr.total .zero{{color:#8FA5BA}}
.legend{{display:flex;flex-wrap:wrap;gap:16px;align-items:center;padding:10px 20px;font-size:.82em;color:#4A5D70;background:#F5F8FB;border-top:1px solid #E1E8EF}}
.legend i{{display:inline-block;width:22px;height:11px;border-radius:3px;margin-right:6px;vertical-align:middle}}.legend .note{{color:#7A8A9A}}
</style>'''
 body=(f'<div class="card"><div class="hdr"><div><h3>Capacity Gap Analysis · {escape(label)}</h3><div class="sub">Well → Manifold → CPS · all rates in mbd</div></div>'
  f'<div class="pill">Δ measured vs <b>{bl}</b></div></div>{kp}<div class="wrap"><table><thead>{head}</thead><tbody>{rows}</tbody></table></div>{legend}</div>')
 return f'<!DOCTYPE html><html><head><meta charset="utf-8"><title>IIC Gap Table {escape(label)}</title>{css}</head><body>{body}</body></html>'
def export_excel(g,w,caps,basis='RMT_OE'):
 bl,dcol=basis_names(basis)
 head={'CPS':'CPS','Manifold':'Manifold','RMT_OE':'RMT + OE\n(RMT_OE)','RMT_TARGET':'RMT Net\n(RMT_TARGET)','WELL_CAPACITY':'Well capacity','AGREED_TARGET':'Agreed target',
  'MF_CAPACITY':'Max manifold capacity','MF_RATE':'Manifold injection rate','CPS_CAPACITY':'Max CPS capacity','CPS_RATE':'CPS injection rate','IIC':'IIC',
  'WELL_GAP':f'Well gap (Agreed − {bl})','MF_GAP_AGREED':'MF shortfall to Agreed','MF_GAP_RMT':f'MF shortfall to {bl}','CPS_GAP_AGREED':'CPS shortfall to Agreed','CPS_GAP_RMT':f'CPS shortfall to {bl}'}
 def xl_heat(v):
  s=gap_severity(v);return 'FFFFFF' if not s else {'low':'FCEFC7','med':'F8D49A','high':'EFA7A2'}[s[1]]
 def clean(v):return None if pd.isna(v) else (0.0 if abs(float(v))<.05 else float(v))
 wb=Workbook();ws=wb.active;ws.title='Capacity Gap TABLE'
 white=Font(bold=True,color='FFFFFF');ctr=Alignment(horizontal='center',vertical='center',wrap_text=True)
 for a,b,title,col in [(1,2,'','12304D'),(3,4,'RESERVOIR DEMAND','2F6FB5'),(5,6,'WELL','13817F'),(7,8,'MANIFOLD','6A54A0'),(9,10,'CPS','2E4790'),(11,11,'FINAL','0E9A6E'),(12,16,f'CAPACITY GAP · Δ vs {bl}','B5402F')]:
  if a!=b:ws.merge_cells(start_row=1,start_column=a,end_row=1,end_column=b)
  ws.cell(1,a,title)
  for j in range(a,b+1):ws.cell(1,j).fill=PatternFill('solid',fgColor=col);ws.cell(1,j).font=white;ws.cell(1,j).alignment=ctr
 ws.row_dimensions[1].height=24
 for j,h in enumerate(DETAIL,1):
  c=ws.cell(2,j,head[h]+(' ★ Δ basis' if h==dcol else ''));c.alignment=ctr;c.font=Font(bold=True,color='22384F')
  c.fill=PatternFill('solid',fgColor='FFF1CC' if h==dcol else ('FBEAE6' if j>=12 else 'EEF3F8'))
 ws.row_dimensions[2].height=48
 for i,(_,r) in enumerate(visible(g).iterrows(),3):
  for j,k in enumerate(DETAIL,1):
   v=r[k];cell=ws.cell(i,j,None if pd.isna(v) else (str(v) if j<=2 else clean(v)))
   cell.alignment=Alignment(vertical='center',horizontal='left' if j<=2 else 'right')
   if j==1:cell.font=Font(bold=True,color='12304D')
   if j>=12:cell.fill=PatternFill('solid',fgColor=xl_heat(v))
   elif k==dcol:cell.fill=PatternFill('solid',fgColor='FFF8E5')
   elif k=='IIC':cell.fill=PatternFill('solid',fgColor='F0FAF5');cell.font=Font(bold=True,color='0B7A55')
   if j>2:cell.number_format='#,##0.0;[Red]-#,##0.0;0.0'
 for _,ids in g.groupby('CPS',sort=False).groups.items():
  first=min(ids)+3;last=max(ids)+3
  if last>first:
   for j in [1,9,10,11,15,16]:ws.merge_cells(start_row=first,start_column=j,end_row=last,end_column=j)
 end=len(g)+3;ws.cell(end,1,'TOTAL');ws.merge_cells(start_row=end,start_column=1,end_row=end,end_column=2);tt=total(g)
 for j,k in enumerate(DETAIL[2:],3):c=ws.cell(end,j,clean(tt[k]));c.number_format='#,##0.0;-#,##0.0;0.0'
 for j in range(1,17):ws.cell(end,j).fill=PatternFill('solid',fgColor='12304D');ws.cell(end,j).font=Font(bold=True,color='FFB3A6' if j>=12 else 'FFFFFF')
 thin=Side(style='thin',color='C9D4DF')
 for row in ws.iter_rows(min_row=2,max_row=end):
  for c in row:c.border=Border(left=thin,right=thin,top=thin,bottom=thin)
 for j in range(1,17):ws.column_dimensions[get_column_letter(j)].width=19 if j>=12 else (11 if j<=2 else 14)
 ws.freeze_panes='C3'
 for name,frame in [('Well Data',w),('Capacity Inputs',caps)]:
  sh=wb.create_sheet(name);sh.append(list(frame.columns))
  for c in sh[1]:c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='12304D')
  for row in frame.itertuples(index=False,name=None):sh.append([None if pd.isna(v) else v for v in row])
  sh.freeze_panes='A2'
 out=io.BytesIO();wb.save(out);return out.getvalue()
def allocate(w,g):
 d=w.copy();keys=['System','Facility Manifold'];m=g.rename(columns={'CPS':'System','Manifold':'Facility Manifold'})
 d=d.merge(m[keys+['MF_RATE','CPS_RATE']],on=keys,how='left',validate='many_to_one')
 d['MF allocated']=(d.MF_RATE*d.AGREED_TARGET/d.groupby(keys).AGREED_TARGET.transform('sum').replace(0,np.nan)).fillna(0)
 d['CPS allocated']=(d['MF allocated']*d.CPS_RATE/d.groupby('System')['MF allocated'].transform('sum').replace(0,np.nan)).fillna(0)
 return d
def stages(d):return [float(d.RMT_OE.sum()),float(d.AGREED_TARGET.sum()),float(d['MF allocated'].sum()),float(d['CPS allocated'].sum()),float(d['CPS allocated'].sum())]
def bricks(vals,title,font,size,palette):
 first,agreed,mf,cps,final=vals;loss,blue=PALETTES[palette]
 changes=[first,agreed-first,mf-agreed,cps-mf,final]
 fig=go.Figure(go.Waterfall(x=['RMT + OE','Well / Agreed','Manifold','CPS','Final IIC'],measure=['absolute','relative','relative','relative','total'],y=changes,
  text=[f'{first:,.1f}']+[f'{v:+,.1f}' for v in changes[1:4]]+[f'{final:,.1f}'],textposition='outside',textfont={'size':size+3,'color':'#173F62'},
  decreasing={'marker':{'color':loss,'line':{'color':'#18324B','width':1.4}}},increasing={'marker':{'color':'#10A97B'}},totals={'marker':{'color':blue,'line':{'color':'#18324B','width':1.4}}},connector={'line':{'color':'#A1B5C7','width':2}}))
 fig.update_layout(template='plotly_white',height=550,font={'family':font,'size':size+1},margin=dict(t=45,l=55,r=30,b=55),yaxis_title='Injection (mbd)',showlegend=False)
 fig.update_yaxes(gridcolor='#E6EDF3',zeroline=False);return fig
GAP_COLORS=('#E08A1E','#8E62A6','#C83E4D')
def gsnap(v):return 0.0 if abs(v)<.05 else v
def gap_chain(g,basis="RMT_OE"):
 """Sequential gaps: Gap 1 wells, Gap 2 manifold, Gap 3 CPS. They add up to RMT+OE minus final IIC."""
 c=g.drop_duplicates('CPS');demand=float(g[basis].sum());agreed=float(g.AGREED_TARGET.sum());mf=float(g.MF_RATE.sum());final=float(c.CPS_RATE.sum())
 return demand,demand-agreed,agreed-mf,mf-final,final
def gap_split(g,by,basis="RMT_OE"):
 """Gap 1/2/3 per CPS (by='CPS') or per manifold (by='Manifold'). Gap 3 is a CPS-level limit, so it is only split by CPS."""
 d=g.assign(G1=g[basis]-g.AGREED_TARGET,G2=g.AGREED_TARGET-g.MF_RATE)
 if by=='CPS':
  r=d.groupby('CPS',as_index=False).agg(G1=('G1','sum'),G2=('G2','sum'),avail=('MF_RATE','sum'))
  r=r.merge(g.drop_duplicates('CPS')[['CPS','CPS_RATE']],on='CPS',how='left');r['G3']=r.avail-r.CPS_RATE.fillna(r.avail);r['Name']=r.CPS
 else:
  r=d[['Manifold','G1','G2']].copy();r['G3']=0.0;r['Name']=d.Manifold
 r['Total']=r.G1+r.G2+r.G3;return r[['Name','G1','G2','G3','Total']]
def gap_bridge(g,font,size,pct=False,cps=None,basis="RMT_OE",catchup=False):
 """Gap bridge (RMT+OE > Gap 1 wells > Gap 2 manifold > Gap 3 CPS > final IIC) plus a stacked view of where each gap sits."""
 from plotly.subplots import make_subplots
 d=g if cps is None else g[g.CPS==cps]
 demand,g1,g2,g3,final=gap_chain(d,basis);tot=demand-final;dm=demand or 1;k=100/dm if pct else 1;u='%' if pct else 'mbd'
 r=gap_split(d,'CPS' if cps is None else 'Manifold',basis).sort_values('Total')
 lv=[demand,demand-g1,demand-g1-g2,final]
 base=[0]+[min(lv[i],lv[i+1])*k for i in range(3)]+[0];top=[demand*k]+[max(lv[i],lv[i+1])*k for i in range(3)]+[final*k]
 fmt=lambda v:f'{v*k:,.1f}'+('%' if pct else '')
 gl=lambda v:('0.0' if gsnap(v*k)==0 else f'{-v*k:+,.1f}')+('%' if pct else f'<br>({100*gsnap(v)/dm:.1f}%)')
 lab=[fmt(demand)]+[gl(v) for v in (g1,g2,g3)]+[fmt(final)+('' if pct else f'<br>({100*final/dm:.1f}%)')]
 names=[('RMT Net<br>demand' if basis=='RMT' else 'RMT_OE<br>demand'),'<b>Gap 1</b><br>Well capacity','<b>Gap 2</b><br>Manifold','<b>Gap 3</b><br>CPS','Final<br>IIC']
 fig=make_subplots(rows=1,cols=2,column_widths=[.5,.5],horizontal_spacing=.1,subplot_titles=(f'<b>Gap bridge</b>: from {"RMT Net" if basis=="RMT" else "RMT_OE"} demand to final IIC'+(f' ({cps})' if cps else ''),'<b>Where is the gap?</b> by '+('CPS' if cps is None else 'manifold')+f' ({u})'))
 fig.add_trace(go.Bar(x=names,y=[t-b for t,b in zip(top,base)],base=base,marker={'color':['#2F6FB5',*GAP_COLORS,'#10A97B'],'line':{'color':'#18324B','width':1.2}},text=lab,textposition='outside',cliponaxis=False,textfont={'size':size,'color':'#173F62'},showlegend=False,hoverinfo='skip'),row=1,col=1)
 for i,v in enumerate(lv[:3]):fig.add_shape(type='line',x0=i+.4,x1=i+.6,y0=v*k,y1=v*k,line={'color':'#A1B5C7','width':2},row=1,col=1)
 span=max(tot,demand*.02,1e-6);lo=max(0,final-.45*span)*k;hi=(max(demand,float(d.RMT_OE.sum()) if catchup else demand)+.35*span)*k
 if catchup:
  oe=float(d.RMT_OE.sum());net=demand;diff=max(0,oe-net)
  if diff>0:
   fig.add_shape(type='rect',x0=-.39,x1=.39,y0=net*k,y1=oe*k,xref='x',yref='y',line=dict(color='#B60D65',width=2.5,dash='dash'),fillcolor='rgba(182,13,101,0.07)',layer='above')
   fig.add_annotation(x=0,y=(net+diff/2)*k,xref='x',yref='y',text=f'RMT Catch Up<br>+{diff:,.1f} mbd',showarrow=False,font=dict(size=size-1,color='#A50B5C'),bgcolor='rgba(255,255,255,0.75)')
 fig.update_yaxes(range=[lo,hi],title='Share of RMT+OE (%)' if pct else 'Injection (mbd)',gridcolor='#E6EDF3',row=1,col=1)
 head=(f'{tot*k:,.1f}% of RMT+OE' if pct else f'{tot:,.1f} mbd ({100*tot/dm:.1f}% of RMT+OE)')
 note=f'<b>Total gap {head}</b><br>Gap 1 is {100*g1/tot:.0f}% of it' if tot>1e-9 else '<b>No gap</b>'
 if lo>0:note+=f'<br><i>Axis starts at {lo:,.0f} {u}</i>'
 fig.add_annotation(x=1,y=1,xref='x domain',yref='y domain',yshift=-6,showarrow=False,xanchor='right',yanchor='top',align='left',text=note,font={'size':size-1,'color':'#173F62'},bgcolor='#F4F8FB',bordercolor='#C9D6E0',row=1,col=1)
 mx=max(float(r.Total.max())*k,1e-6) if len(r) else 1
 for j,nm in enumerate(['Gap 1  Well capacity','Gap 2  Manifold','Gap 3  CPS']):
  if j==2 and cps is not None:continue
  v=r[f'G{j+1}']*k
  fig.add_trace(go.Bar(y=r.Name,x=v,orientation='h',name=nm,marker={'color':GAP_COLORS[j],'line':{'color':'#18324B','width':.8}},text=[f'{x:,.1f}' if x>=.07*mx else '' for x in v],textposition='inside',insidetextanchor='middle',textfont={'color':'white','size':size-1}),row=1,col=2)
 fig.add_trace(go.Scatter(y=r.Name,x=r.Total*k+.015*mx,mode='text',text=[f'<b>{gsnap(x*k):,.1f}</b>' for x in r.Total],textposition='middle right',textfont={'size':size,'color':'#173F62'},showlegend=False,hoverinfo='skip'),row=1,col=2)
 fig.update_xaxes(range=[0,mx*1.22],title=f'Gap vs RMT Net ({u})' if basis=='RMT' else f'Gap vs RMT_OE ({u})',gridcolor='#E6EDF3',row=1,col=2)
 if cps is not None and g3>.05:fig.add_annotation(x=1,y=0,xref='x2 domain',yref='y2 domain',xanchor='right',yanchor='bottom',showarrow=False,align='right',text=f'Gap 3 (CPS limit) = {fmt(g3)}<br>shared by the whole CPS',font={'size':size-1,'color':GAP_COLORS[2]})
 fig.update_layout(template='plotly_white',barmode='stack',height=600,font={'family':font,'size':size},margin=dict(t=70,l=60,r=30,b=90),legend={'orientation':'h','x':.52,'y':-.16,'traceorder':'normal'});return fig
SCALES2={'Green → Red':[[0,'#35C878'],[.3,'#B9E79D'],[.55,'#F7D26A'],[1,'#BA1234']],'Rainbow':'Turbo','Reds':'Reds','Viridis':'Viridis','Blue → Red':'RdBu_r'}
def tree_chart(w,hierarchy,metric,area,scheme,zmin,zmax,mode,reverse,font,size):
 d=w.copy();d['Gap mbd']=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY);d['Agreed gap mbd']=np.maximum(0,d.RMT_OE-d.AGREED_TARGET)
 d['Gap %']=np.where(d.RMT_OE>0,100*d['Gap mbd']/d.RMT_OE,0);d['Shortfall']=d[metric];d['Area']=np.maximum(d[area],.01)
 path={'CPS → Reservoir → Well':['System','Reservoir','Well'],'Reservoir → CPS → Well':['Reservoir','System','Well'],'Reservoir → Well':['Reservoir','Well']}[hierarchy]
 d=d.groupby(path,as_index=False).agg({'Area':'sum','Shortfall':'sum','RMT_OE':'sum','WELL_CAPACITY':'sum','AGREED_TARGET':'sum'})
 scale=SCALES2[scheme];scale=scale+'_r' if reverse and isinstance(scale,str) else ([[1-p,c] for p,c in reversed(scale)] if reverse else scale)
 transform=lambda x:np.log1p(np.maximum(np.asarray(x,dtype=float),0)) if mode=='Logarithmic' else np.asarray(x,dtype=float)
 mx=max(zmin+.001,zmax if zmax>0 else float(d.Shortfall.max()));d['Colour']=transform(d.Shortfall)
 fig=px.treemap(d,path=[px.Constant('IIC')]+path,values='Area',color='Colour',color_continuous_scale=scale,range_color=[float(transform([zmin])[0]),float(transform([mx])[0])],custom_data=['Shortfall','RMT_OE','WELL_CAPACITY'])
 fig.update_traces(textinfo='label',textfont={'size':size},marker={'line':{'width':1.5,'color':'white'}},hovertemplate='<b>%{label}</b><br>Gap: %{customdata[0]:,.1f}<br>RMT+OE: %{customdata[1]:,.1f}<br>Well capacity: %{customdata[2]:,.1f}<extra></extra>')
 ticks=np.linspace(zmin,mx,6);fig.update_layout(template='plotly_white',height=900,font={'family':font,'size':size},margin=dict(t=25,l=5,r=5,b=5),coloraxis_colorbar=dict(title=metric,tickvals=transform(ticks).tolist(),ticktext=[f'{v:,.1f}' for v in ticks]));return fig,d
@st.cache_data(show_spinner=False)
def reservoir_code(value):
 """Translate IIC reservoir names and coordinate UNIQUE_ID suffixes."""
 v=re.sub(r'[^A-Z0-9]', '', str(value).upper())
 return {'MAINPAY':'MP','MP':'MP','UPPERSHALE':'US','US':'US',
         'MISHRIF':'MISH','MISH':'MISH'}.get(v,v)

def coordinate_id(value):
 """Normalize the entire well/reservoir identity, retaining R versus RU and sidetrack letters."""
 parts=str(value).strip().rsplit('_',1)
 if len(parts)!=2:return None
 return (well_key(parts[0]),reservoir_code(parts[1]))

@st.cache_data(show_spinner=False)
def load_coords(blob):
 x=pd.ExcelFile(io.BytesIO(blob),engine='openpyxl')
 w=pd.read_excel(x,sheet_name='WellCorrds' if 'WellCorrds' in x.sheet_names else x.sheet_names[0])
 cols={str(c).strip().lower():c for c in w.columns}
 name=next((cols[k] for k in ['unique_id','wellname','well','well name'] if k in cols),None)
 if name is None or 'x' not in cols or 'y' not in cols:
  raise ValueError('WellCorrds needs UNIQUE_ID (or WELLNAME), X and Y columns')
 w=w.rename(columns={name:'UNIQUE_ID',cols['x']:'X',cols['y']:'Y'}).copy()
 w['X']=pd.to_numeric(w.X,errors='coerce');w['Y']=pd.to_numeric(w.Y,errors='coerce')
 w['Identity']=w.UNIQUE_ID.map(coordinate_id)
 # Legacy coordinates without suffix: only allow a unique, unambiguous well row.
 if w.Identity.notna().sum()==0:
  w['Key']=w.UNIQUE_ID.map(well_key)
  w['Identity']=list(zip(w.Key,['']*len(w)))
 w=w.dropna(subset=['X','Y','Identity']).copy()
 duplicates=w[w.Identity.duplicated(keep=False)]
 if not duplicates.empty:
  raise ValueError('Duplicate well/reservoir UNIQUE_ID in WellCorrds: '+', '.join(duplicates.UNIQUE_ID.astype(str).head(8)))
 cps=pd.read_excel(x,sheet_name='CPS Coordinates') if 'CPS Coordinates' in x.sheet_names else pd.DataFrame(columns=['Name','X','Y'])
 return w,cps
def shape_polygons(upload):
 import shapefile
 blob=upload.getvalue()
 if upload.name.lower().endswith('.zip'):
  with zipfile.ZipFile(io.BytesIO(blob)) as z:
   shp=next((n for n in z.namelist() if n.lower().endswith('.shp')),None)
   if not shp:raise ValueError('ZIP does not contain .shp')
   base=shp[:-4];shx=next((n for n in z.namelist() if n.lower()==(base+'.shx').lower()),None);dbf=next((n for n in z.namelist() if n.lower()==(base+'.dbf').lower()),None)
   reader=shapefile.Reader(shp=io.BytesIO(z.read(shp)),shx=io.BytesIO(z.read(shx)) if shx else None,dbf=io.BytesIO(z.read(dbf)) if dbf else None)
 else:reader=shapefile.Reader(shp=io.BytesIO(blob))
 out=[]
 for shape in reader.shapes():
  parts=list(shape.parts)+[len(shape.points)]
  for a,b in zip(parts[:-1],parts[1:]):
   if b-a>=3:out.append(shape.points[a:b])
 return out
def add_outlines(fig,polygons,convert=None):
 for poly in polygons:
  x=[p[0] for p in poly];y=[p[1] for p in poly]
  if convert:x,y=convert(x,y)
  fig.add_trace(go.Scatter(x=x+[x[0]],y=y+[y[0]],mode='lines',line={'color':'#2E79B8','width':2.4},hoverinfo='skip',showlegend=False,name='Panel outline'))
def coord_merge(w,coords):
 d=w.copy()
 d['Key']=d.Well.map(well_key)
 d['ReservoirCode']=d.Reservoir.map(reservoir_code)
 d['Identity']=list(zip(d.Key,d.ReservoirCode))
 # Match BOTH well and reservoir. RU-521_US is distinct from R-521_US and RU-521_MP.
 # Never assign coordinates from a different reservoir or a different well.
 matched=d.merge(coords[['Identity','X','Y']],on='Identity',how='left',validate='many_to_one')
 return matched.drop(columns=['Identity','ReservoirCode'])
def local_map(w,cps,polys,view,bubble_max,color,labels,only_gaps,font,size,contour_bins=25,cps_shape='star',cps_colour='#2563EB'):
 d=w.dropna(subset=['X','Y']).copy();d['Gap']=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY)
 if only_gaps:d=d[d.Gap>0.00001]
 # Reset filtered indices: area/gap filters leave sparse source indices.
 d=d.reset_index(drop=True)
 fig=go.Figure();add_outlines(fig,polys)
 if d.empty:return fig,d
 maxcap=max(float(d.WELL_CAPACITY.max()),.01);sizes=5+(bubble_max-5)*np.sqrt(np.maximum(d.WELL_CAPACITY,0)/maxcap)
 z=d.Gap if color=='Gap' else d.WELL_CAPACITY
 if view in ['Contour','Saturation / full colour'] and len(d)>=3:
  # Interpolate only inside the convex hull of the available well coordinates.
  from scipy.interpolate import griddata
  from scipy.spatial import Delaunay
  xy=d[['X','Y']].to_numpy();vals=z.to_numpy(dtype=float)
  if np.linalg.matrix_rank(xy-xy.mean(axis=0))>=2:
   xx=np.linspace(d.X.min(),d.X.max(),contour_bins);yy=np.linspace(d.Y.min(),d.Y.max(),contour_bins);gx,gy=np.meshgrid(xx,yy)
   try:
    grid=griddata(xy,vals,(gx,gy),method='linear');inside=Delaunay(xy).find_simplex(np.c_[gx.ravel(),gy.ravel()])>=0;grid.ravel()[~inside]=np.nan
    if view=='Contour':fig.add_trace(go.Contour(x=xx,y=yy,z=grid,colorscale='RdYlGn_r' if color=='Gap' else 'Turbo',opacity=.77,contours={'showlabels':True},colorbar={'title':color+' mbd'}))
    else:fig.add_trace(go.Heatmap(x=xx,y=yy,z=grid,colorscale='RdYlGn_r' if color=='Gap' else 'Turbo',opacity=.78,colorbar={'title':color+' mbd'}))
   except Exception:pass
 if view not in ['Contour','Saturation / full colour']:
  custom=np.stack([d.Well,d.Reservoir,d.CPS,d.WELL_CAPACITY,d.Gap],axis=-1)
  fig.add_trace(go.Scatter(x=d.X,y=d.Y,mode='markers+text' if labels else 'markers',text=d.Well if labels else None,textposition='top center',customdata=custom,
   hovertemplate='<b>%{customdata[0]}</b><br>%{customdata[1]} / %{customdata[2]}<br>Capacity: %{customdata[3]:,.1f} mbd<br>Gap: %{customdata[4]:,.1f} mbd<extra></extra>',
   marker={'size':sizes if view=='Capacity bubbles' else np.full(len(d),max(7,bubble_max*.38)),'color':z,'colorscale':'RdYlGn_r' if color=='Gap' else 'Turbo','showscale':True,'colorbar':{'title':color+' mbd'},'line':{'color':'#183A59','width':.5},'opacity':.83},name='Wells'))
 else:fig.add_trace(go.Scatter(x=d.X,y=d.Y,mode='markers',marker={'size':4,'color':'#243E5B','opacity':.55},customdata=np.stack([d.Well,d.Gap],axis=-1),hovertemplate='%{customdata[0]}<br>Gap: %{customdata[1]:,.1f}<extra></extra>',showlegend=False))
 if len(cps):
  cp=cps.dropna(subset=['X','Y']);fig.add_trace(go.Scatter(x=cp.X,y=cp.Y,mode='markers+text',text=cp.Name,textposition='top center',name='CPS',marker={'symbol':cps_shape,'size':22,'color':cps_colour,'line':{'color':'#173A5B','width':1.8}}))
 fig.update_layout(template='plotly_white',height=780,font={'family':font,'size':size},margin=dict(t=20,l=15,r=15,b=20),xaxis={'visible':False},yaxis={'visible':False,'scaleanchor':'x','scaleratio':1},plot_bgcolor='#F8FCFF')
 return fig,d

def region_filter(frame, region):
    """Use the well prefix for well rows; use CPS name only for facility markers."""
    if region == 'All':
        return frame.copy()
    if 'Well' in frame.columns:
        # Ru/RU always South, R always North, irrespective of CPS assignment.
        return frame[frame.Well.map(well_region).eq(region)].copy()
    cps_col = 'CPS' if 'CPS' in frame.columns else ('System' if 'System' in frame.columns else ('Name' if 'Name' in frame.columns else None))
    if cps_col is None:
        return frame.iloc[0:0].copy()
    cps = frame[cps_col].map(cps_name)
    valid = [f'CPS{i}' for i in range(1, 6)] if region == 'North' else ['CPS6','CPS7']
    return frame[cps.isin(valid)].copy()

def gap_band(value):
    """Consistent capacity-gap severity used by maps and connection diagrams."""
    v=max(0.0,float(value) if pd.notna(value) else 0.0)
    if v <= 0.01: return 'No gap', '#22A06B'
    if v <= 5: return 'Low (0–5 mbd)', '#F4D35E'
    if v <= 15: return 'Medium (5–15 mbd)', '#F08A4B'
    return 'High (>15 mbd)', '#C83E4D'

def world_map(w,cps,polys,epsg,bubble_max,only_gaps,font,size,labels=False,
              map_view='Capacity bubbles',colour_by='Gap',contour_radius=28,cps_shape='star',cps_colour='#2563EB'):
 """Street basemap with selectable well bubbles, gap colours and interpolated intensity layers."""
 from pyproj import Transformer
 transformer=Transformer.from_crs(f'EPSG:{epsg}','EPSG:4326',always_xy=True)
 d=w.dropna(subset=['X','Y']).copy();d['Gap']=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY)
 if only_gaps:d=d[d.Gap>0.00001]
 # Reset filtered indices: area/gap filters leave sparse source indices.
 d=d.reset_index(drop=True)
 fig=go.Figure();lon=np.array([]);lat=np.array([])
 if len(d):
  lon,lat=transformer.transform(d.X.to_numpy(),d.Y.to_numpy());d['lon']=lon;d['lat']=lat
  if not (np.isfinite(lon).all() and np.isfinite(lat).all() and np.all(np.abs(lat)<=90)):
   raise ValueError('Invalid CRS transformation. Check EPSG code.')
  d['Gap band']=d.Gap.map(lambda v:gap_band(v)[0]);d['Gap colour']=d.Gap.map(lambda v:gap_band(v)[1])
  value_col={'Gap':'Gap','Well capacity':'WELL_CAPACITY','RMT + OE':'RMT_OE'}[colour_by]
  maxcap=max(float(d.WELL_CAPACITY.max()),.01)
  sizes=6+(bubble_max-6)*np.sqrt(np.maximum(d.WELL_CAPACITY,0)/maxcap)
  if map_view in ['Contour','Saturation fill']:
   # Density layer is a spatially smoothed visualisation of the selected well metric.
   fig.add_trace(go.Densitymap(lon=lon,lat=lat,z=d[value_col],radius=contour_radius,
    colorscale='RdYlGn_r' if colour_by=='Gap' else 'Turbo',showscale=True,
    colorbar={'title':value_col+' (mbd)'},opacity=.68,name='Interpolated '+value_col,
    hovertemplate='Interpolated '+value_col+': %{z:,.1f} mbd<extra></extra>'))
   # Keep individual well points available for inspection on top of the filled surface.
   fig.add_trace(go.Scattermap(lon=lon,lat=lat,mode='markers',customdata=np.stack([d.Well,d.Reservoir,d.WELL_CAPACITY,d.Gap,d['Gap band']],axis=-1),
    hovertemplate='<b>%{customdata[0]}</b><br>%{customdata[1]}<br>Well capacity: %{customdata[2]:,.1f} mbd<br>Capacity gap: %{customdata[3]:,.1f} mbd<br>Status: %{customdata[4]}<extra></extra>',
    marker={'size':6,'color':'#243E5B','opacity':.55},name='Well locations'))
  elif map_view=='Gap colours':
   for band,colour in [('No gap','#22A06B'),('Low (0–5 mbd)','#F4D35E'),('Medium (5–15 mbd)','#F08A4B'),('High (>15 mbd)','#C83E4D')]:
    part=d[d['Gap band']==band]
    if part.empty:continue
    fig.add_trace(go.Scattermap(lon=part.lon,lat=part.lat,mode='markers'+('+text' if labels else ''),
     text=part.Well if labels else None,textposition='top center',
     customdata=np.stack([part.Well,part.Reservoir,part.WELL_CAPACITY,part.Gap],axis=-1),
     hovertemplate='<b>%{customdata[0]}</b><br>%{customdata[1]}<br>Well capacity: %{customdata[2]:,.1f} mbd<br>Capacity gap: %{customdata[3]:,.1f} mbd<extra></extra>',
     marker={'size':np.maximum(7,bubble_max*.34),'color':colour,'opacity':.88},name=band))
  else:
   for band,colour in [('No gap','#22A06B'),('Low (0–5 mbd)','#F4D35E'),('Medium (5–15 mbd)','#F08A4B'),('High (>15 mbd)','#C83E4D')]:
    part=d[d['Gap band']==band]
    if part.empty:continue
    # Calculate sizes from the filtered subset directly; never depend on source row indices.
    part_sizes=6+(bubble_max-6)*np.sqrt(np.maximum(part.WELL_CAPACITY.to_numpy(dtype=float),0)/maxcap)
    fig.add_trace(go.Scattermap(lon=part.lon,lat=part.lat,mode='markers'+('+text' if labels else ''),
     text=part.Well if labels else None,textposition='top center',
     customdata=np.stack([part.Well,part.Reservoir,part.WELL_CAPACITY,part.Gap],axis=-1),
     hovertemplate='<b>%{customdata[0]}</b><br>%{customdata[1]}<br>Well capacity: %{customdata[2]:,.1f} mbd<br>Capacity gap: %{customdata[3]:,.1f} mbd<extra></extra>',
     marker={'size':part_sizes,'color':colour,'opacity':.88},name=band))
 if len(cps):
  cp=cps.dropna(subset=['X','Y']).copy();clon,clat=transformer.transform(cp.X.to_numpy(),cp.Y.to_numpy())
  # Use the same prominent star symbol for CPS facilities on every street map.
  fig.add_trace(go.Scattermap(lon=clon,lat=clat,mode='markers+text',text=cp.Name.astype(str),textposition='top center',
   customdata=np.stack([cp.Name.astype(str)],axis=-1),
   hovertemplate='<b>%{customdata[0]}</b><br>CPS facility<extra></extra>',
   marker={'symbol':cps_shape,'size':21,'color':cps_colour,'allowoverlap':True},name='CPS facilities'))
 for poly in polys:
  xx=[p[0] for p in poly];yy=[p[1] for p in poly];lo,la=transformer.transform(xx,yy)
  fig.add_trace(go.Scattermap(lon=list(lo)+[lo[0]],lat=list(la)+[la[0]],mode='lines',line={'color':'#207BB6','width':3},showlegend=False,hoverinfo='skip',name='Panel outline'))
 center_lon=float(np.nanmean(lon)) if len(d) else 47.0;center_lat=float(np.nanmean(lat)) if len(d) else 31.0
 fig.update_layout(map={'style':'open-street-map','center':{'lon':center_lon,'lat':center_lat},'zoom':10},
  height=760,margin=dict(t=10,b=10,l=10,r=10),font={'family':font,'size':size},
  legend={'title':'Well capacity gap','orientation':'h','yanchor':'bottom','y':0.01,'xanchor':'left','x':0.01},
  uirevision='iic-street-map')
 return fig

def connection_data(w,g):
    """Create directed Reservoir > Well > Manifold > CPS links with independent node gaps."""
    d=w.copy()
    d['Well gap']=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY)
    d['Well node']=d['Well'].astype(str)+' | '+d['Reservoir'].astype(str)
    d['MF node']=d.System+' / '+d['Facility Manifold']
    d['CPS node']=d.System
    m=g.copy();m['MF node']=m.CPS+' / '+m.Manifold
    mf_gap=dict(zip(m['MF node'],(-m.MF_GAP_RMT).clip(lower=0)))
    cps_gap=dict(zip(m.drop_duplicates('CPS').CPS,(-m.drop_duplicates('CPS').CPS_GAP_RMT).clip(lower=0)))
    nodes=[];links=[]
    def add(level,key,display,gap):
        ident=(level,str(key))
        if ident not in nodes:nodes.append(ident)
        return nodes.index(ident)
    for _,r in d.iterrows():
        reservoir=add('Reservoir',r.Reservoir,r.Reservoir,0)
        well=add('Well',r['Well node'],r.Well,r['Well gap'])
        mf=add('Manifold',r['MF node'],r['MF node'],mf_gap.get(r['MF node'],0))
        cps=add('CPS',r['CPS node'],r['CPS node'],cps_gap.get(r['CPS node'],0))
        value=max(.03,float(r.AGREED_TARGET))
        links.extend([(reservoir,well,value),(well,mf,value),(mf,cps,value)])
    # Deduplicate aggregate links so one manifold->CPS edge is not repeated for each well.
    linkdf=pd.DataFrame(links,columns=['source','target','value']).groupby(['source','target'],as_index=False).value.sum()
    meta=[]
    well_gap=d.groupby('Well node')['Well gap'].sum().to_dict()
    for level,key in nodes:
        deficit={'Reservoir':0,'Well':well_gap.get(key,0),'Manifold':mf_gap.get(key,0),'CPS':cps_gap.get(key,0)}[level]
        meta.append({'Level':level,'Name':key,'Gap mbd':float(deficit)})
    return nodes,linkdf,pd.DataFrame(meta)

def connection_chart(w,g,view='Reservoir → Well → Manifold → CPS',threshold=0,top_wells=45,font='Arial',size=12):
    d=w.copy();d['Gap']=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY)
    if threshold>0:d=d[d.Gap>=threshold]
    if top_wells:d=d.sort_values('Gap',ascending=False).head(top_wells)
    if d.empty:return None,pd.DataFrame()
    nodes,links,meta=connection_data(d,g)
    if view=='Well → Manifold → CPS':
        kept=[i for i,(level,_) in enumerate(nodes) if level!='Reservoir']
        mapping={old:new for new,old in enumerate(kept)}
        links=links[links.source.isin(kept)&links.target.isin(kept)].copy()
        links['source']=links.source.map(mapping);links['target']=links.target.map(mapping)
        meta=meta.iloc[kept].reset_index(drop=True)
        nodes=[nodes[i] for i in kept]
    labels=[];colors=[];hovers=[]
    gap_lookup={}
    for _,row in meta.iterrows():
        labels.append(row['Name'])
        gap=float(row['Gap mbd']); band,colour=gap_band(gap)
        colors.append(colour);gap_lookup[len(labels)-1]=(gap,band,colour)
        hovers.append(f"{row['Level']}: {row['Name']}<br>Capacity gap: {gap:,.1f} mbd<br>Severity: {band}")
    # Colour each connection by the downstream capacity constraint. Well-level links
    # therefore inherit the well's gap severity; facility links inherit facility gap.
    link_colours=[];link_hover=[];link_labels=[]
    meta_gap={(str(row['Level']),str(row['Name'])):float(row['Gap mbd']) for _,row in meta.iterrows()}
    for _,edge in links.iterrows():
        target=int(edge.target);source=int(edge.source)
        source_level,source_name=nodes[source];target_level,target_name=nodes[target]
        gap,band,colour=gap_lookup.get(target,(0.0,'No gap','#22A06B'))
        if source_level=='Well' and target_level=='Manifold':
            gap,band,colour=gap_lookup.get(source,(gap,band,colour))
        label=''
        # Numeric gap labels are intentionally restricted to Manifold → CPS links.
        # Keep manifold and CPS shortfalls separate because they are different constraints.
        if source_level=='Manifold' and target_level=='CPS':
            mf_gap_value=meta_gap.get(('Manifold',str(source_name)),0.0)
            cps_gap_value=meta_gap.get(('CPS',str(target_name)),0.0)
            active=[v for v in (mf_gap_value,cps_gap_value) if v>0.01]
            if active:
                dominant=max(active)
                band,colour=gap_band(dominant)
                parts=[]
                if mf_gap_value>0.01:parts.append(f'MF {mf_gap_value:,.1f}')
                if cps_gap_value>0.01:parts.append(f'CPS {cps_gap_value:,.1f}')
                label=' / '.join(parts)
            gap=max(mf_gap_value,cps_gap_value)
        link_colours.append(colour)
        link_labels.append(label)
        link_hover.append(f"Agreed flow: {edge.value:,.1f} mbd<br>Capacity gap: {gap:,.1f} mbd<br>Severity: {band}" + (f"<br>{label} mbd" if label else ''))
    # Preserve true flow hierarchy; link widths show agreed injection and colours show gap severity.
    fig=go.Figure(go.Sankey(arrangement='snap',node={'label':labels,'color':colors,'pad':15,'thickness':19,
        'line':{'color':'#FFFFFF','width':1.2},'customdata':hovers,'hovertemplate':'%{customdata}<extra></extra>'},
        link={'source':links.source,'target':links.target,'value':links.value,'color':link_colours,
              'label':link_labels,'customdata':link_hover,'hovertemplate':'%{customdata}<extra></extra>'}))
    fig.update_layout(title=view,font={'family':font,'size':size},height=max(620,min(1550,450+len(d)*13)),margin=dict(t=70,l=15,r=15,b=25),paper_bgcolor='#F8FBFF')
    return fig,meta

def project_map_inputs(w,cps,polys,epsg=32638):
    from pyproj import Transformer
    tf=Transformer.from_crs(f'EPSG:{epsg}','EPSG:4326',always_xy=True)
    d=w.copy();cp=cps.copy()
    mask=d.X.notna() & d.Y.notna()
    lon,lat=tf.transform(d.loc[mask,'X'].to_numpy(),d.loc[mask,'Y'].to_numpy())
    d.loc[mask,'X']=lon;d.loc[mask,'Y']=lat
    if len(cp):
        cp['X']=pd.to_numeric(cp.X,errors='coerce');cp['Y']=pd.to_numeric(cp.Y,errors='coerce')
        mask2=cp.X.notna() & cp.Y.notna()
        lo,la=tf.transform(cp.loc[mask2,'X'].to_numpy(),cp.loc[mask2,'Y'].to_numpy())
        cp.loc[mask2,'X']=lo;cp.loc[mask2,'Y']=la
    polygons=[]
    for poly in polys:
        if poly:
            lo,la=tf.transform([p[0] for p in poly],[p[1] for p in poly]);polygons.append(list(zip(lo,la)))
    return d,cp,polygons

with st.sidebar:
 st.header('📁 IIC');uploaded=st.file_uploader('Full IIC workbook',type=['xlsx'])
 st.subheader('RMT Target');north=st.number_input('North CPS1–5',value=.86,step=.01);south=st.number_input('South CPS6–7',value=.90,step=.01)
 st.subheader('🎨 Appearance');font=st.selectbox('Font',['Arial','Verdana','Tahoma','Georgia']);size=st.slider('Font size',10,20,13);palette=st.selectbox('Flying Bricks palette',list(PALETTES))
if uploaded is None:st.info('Upload an IIC workbook. Map files are optional.');st.stop()
try:wells,caps=load_iic(uploaded.getvalue());wells=add_targets(wells,north,south)
except Exception as e:st.error(str(e));st.stop()
with st.sidebar:
 st.subheader('Facility limits');caps=st.data_editor(caps,num_rows='dynamic',hide_index=True,use_container_width=True)
 for k in ['MF Capacity','CPS Capacity']:caps[k]=pd.to_numeric(caps[k],errors='coerce')
with st.expander('Filters'):
 a,b,c=st.columns(3);res=a.multiselect('Reservoir',sorted(wells.Reservoir.dropna().unique()));sy=b.multiselect('CPS',sorted(wells.System.dropna().unique()));mf=c.multiselect('Manifold',sorted(wells['Facility Manifold'].dropna().unique()))
d=wells.copy()
if res:d=d[d.Reservoir.isin(res)]
if sy:d=d[d.System.isin(sy)]
if mf:d=d[d['Facility Manifold'].isin(mf)]
if d.empty:st.warning('No matching wells');st.stop()
g=gap_table(d,caps);t=total(g)
if res or sy or mf:st.warning('Filtered wells are assessed against full facility limits. Clear filters for system-wide conclusions.')
if g.MF_CAPACITY.isna().any() or g.CPS_CAPACITY.isna().any():st.warning('Some facility limits are missing and treated as unconstrained.')
for col,(name,val) in zip(st.columns(5),[('RMT + OE',t['RMT_OE']),('RMT target',t['RMT_TARGET']),('Well capacity',t['WELL_CAPACITY']),('Agreed target',t['AGREED_TARGET']),('Final IIC',t['IIC'])]):col.metric(name,f'{val:,.1f} mbd')
t1,t10,t2,t3,t4,t5,t6,t7,t8,t9=st.tabs(['📋 Capacity Gap TABLE','🧩 Gap Bridge','🧱 Flying Bricks','📊 Bottleneck Explorer','🔎 Well Explorer','🔥 Gap Heatmap','🟩 Well Treemap','🗺️ Maps','🔗 Well Connection','🗺️🔗 Connection + Map'])
with t1:
 tb1,tb2=st.columns([2,1])
 tbl_basis=tb1.radio('Δ (gap) basis — capacity gaps measured against',['RMT_OE','RMT Net'],horizontal=True,key='tbl_basis',
  help='RMT_OE: gaps vs RMT + OE (Net + catch-up). RMT Net: gaps vs RMT_TARGET (RMT_OE × North/South factor). Agreed-target columns do not change.')
 label=tb2.text_input('Gap analysis date',value='2027-12-31')
 gt_tbl=gap_table(d,caps,'RMT' if tbl_basis=='RMT Net' else 'RMT_OE')
 h=html_gap(gt_tbl,label,font,size,tbl_basis);components.html(h,height=min(1250,330+len(gt_tbl)*40),scrolling=True)
 sfx='RMT_Net' if tbl_basis=='RMT Net' else 'RMT_OE'
 dl1,dl2,_=st.columns([1,1,3])
 dl1.download_button('⬇ HTML Gap Table',h,file_name=f'IIC_Gap_Table_{sfx}.html',mime='text/html')
 dl2.download_button('⬇ Excel Gap Table',export_excel(gt_tbl,d,caps,tbl_basis),file_name=f'IIC_Capacity_Gap_TABLE_{sfx}.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
 st.caption(f'RMT Net (RMT_TARGET) = RMT_OE × {north:.2f} (CPS1–5), × {south:.2f} (CPS6–7). PWRI follows source CPS. The Δ basis selector here only affects this table and its downloads.')
with t10:
 c1,c2=st.columns([1,1]);scope=c1.selectbox('Scope',['All IIC']+sorted(g.CPS.dropna().unique()),key='gb_scope');choice=c2.radio('Starting point',['RMT Net','RMT_OE','RMT Net + RMT_OE'],index=1,horizontal=True,key='gb_basis');basis='RMT_OE' if choice=='RMT_OE' else 'RMT';catchup=choice=='RMT Net + RMT_OE';label='RMT Net' if basis=='RMT' else 'RMT_OE'
 sc=None if scope=='All IIC' else scope;dd=g if sc is None else g[g.CPS==sc];gd,g1,g2,g3,gf=gap_chain(dd,basis);gt=gd-gf;gm=gd or 1
 st.markdown(f'### {scope.upper()} GAP BRIDGE')
 for col,(name,val) in zip(st.columns(4),[('Gap 1 · Well capacity',g1),('Gap 2 · Manifold',g2),('Gap 3 · CPS',g3),('Total gap',gt)]):col.metric(name,f'{gsnap(val):,.1f} mbd',f'{gsnap(100*val/gm):.1f}% of {label}',delta_color='off')
 st.plotly_chart(gap_bridge(g,font,size,False,sc,basis,catchup),use_container_width=True)
 st.dataframe(pd.DataFrame({'Step':[label,'Gap 1 · Well capacity','Gap 2 · Manifold','Gap 3 · CPS','Final IIC'],'mbd':[gd]+[gsnap(-x) for x in (g1,g2,g3)]+[gf],f'% of {label}':[100]+[gsnap(-100*x/gm) for x in (g1,g2,g3)]+[100*gf/gm]}).round(1),hide_index=True,use_container_width=True)
 st.caption(f'Gaps are sequential: Gap 1 = {label} − Agreed target (wells), Gap 2 = Agreed target − Manifold rate, Gap 3 = Manifold rate − CPS rate (Final IIC). They add up to {label} − Final IIC. The "to RMT+OE" columns in the Gap TABLE measure each facility on its own, so they are not additive.')
with t2:
 level=st.radio('Flying Bricks for',['All IIC','CPS','Manifold','Reservoir'],horizontal=True);a=allocate(d,g)
 if level=='All IIC':sub=a;title='IIC'
 elif level=='CPS':choice=st.selectbox('CPS',sorted(a.System.unique()));sub=a[a.System==choice];title=choice
 elif level=='Manifold':choice=st.selectbox('Manifold',sorted((a.System+' / '+a['Facility Manifold']).unique()));sub=a[(a.System+' / '+a['Facility Manifold'])==choice];title=choice
 else:choice=st.selectbox('Reservoir',sorted(a.Reservoir.unique()));sub=a[a.Reservoir==choice];title=choice
 vals=stages(sub);loss=vals[0]-vals[-1];pct=100*loss/vals[0] if vals[0] else 0
 st.markdown(f'### {title.upper()} FLYING BRICKS')
 st.caption('Injection capacity reconciliation')
 k1,k2=st.columns([1,1]);k1.markdown(f'<div style="font-size:28px;font-weight:800;color:#E76855">{loss:,.1f} mbd reduction</div>',unsafe_allow_html=True);k2.markdown(f'<div style="font-size:24px;font-weight:700;color:#526D88">{pct:.1f}% below RMT + OE</div>',unsafe_allow_html=True)
 st.plotly_chart(bricks(vals,title,font,size,palette),use_container_width=True)
 st.info(f'Well capacity: {sub.WELL_CAPACITY.sum():,.1f} | RMT+OE: {vals[0]:,.1f} | Agreed: {vals[1]:,.1f} | Manifold: {vals[2]:,.1f} | Final IIC: {vals[-1]:,.1f} mbd')
 if level!='All IIC':st.caption('Shared facilities are allocated proportionally to wells; this is a diagnostic attribution.')
with t3:
 basis=st.radio('Gap benchmark',['RMT + OE','Agreed target'],horizontal=True);mc='MF_GAP_RMT' if basis=='RMT + OE' else 'MF_GAP_AGREED';cc='CPS_GAP_RMT' if basis=='RMT + OE' else 'CPS_GAP_AGREED'
 m=g[['CPS','Manifold',mc]].copy();m['Shortfall']=-m[mc];m['Group']=m.CPS+' / '+m.Manifold
 st.plotly_chart(px.bar(m,x='Group',y='Shortfall',color='CPS',template='plotly_white',title='Manifold shortfall'),use_container_width=True)
 c=g.drop_duplicates('CPS')[['CPS',cc]].copy();c['Shortfall']=-c[cc]
 st.plotly_chart(px.bar(c,x='CPS',y='Shortfall',template='plotly_white',title='CPS shortfall'),use_container_width=True)
 st.dataframe(m[m.Shortfall>0].sort_values('Shortfall',ascending=False)[['CPS','Manifold','Shortfall']],hide_index=True)
with t4:
 wd=d.assign(Well_Gap=np.minimum(0,d.WELL_CAPACITY-d.RMT_OE));well=st.selectbox('Well',sorted(wd.Well.unique()));st.dataframe(wd[wd.Well==well],hide_index=True)
 st.dataframe(wd.sort_values('Well_Gap').head(30)[['Well','Reservoir','System','RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','Well_Gap']],hide_index=True)
with t5:
 level=st.selectbox('Heatmap level',['CPS','Manifold','Well'])
 if level=='Well':h=d.assign(Well_Gap=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY)).groupby(['System','Well'],as_index=False).Well_Gap.sum();h['Group']=h.System+' / '+h.Well;metrics=['Well_Gap']
 elif level=='Manifold':h=g.copy();h['Group']=h.CPS+' / '+h.Manifold;metrics=['WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT']
 else:h=g.groupby('CPS',as_index=False).agg({'WELL_GAP':'sum','MF_GAP_AGREED':'sum','MF_GAP_RMT':'sum','CPS_GAP_AGREED':'first','CPS_GAP_RMT':'first'}).rename(columns={'CPS':'Group'});metrics=['WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT','CPS_GAP_AGREED','CPS_GAP_RMT']
 rank=st.selectbox('Rank by',metrics);top=st.slider('Maximum rows',5,150,40,5);threshold=st.number_input('Minimum shortfall',0.,10000.,.1,1.)
 v=h[metrics].copy();v=v if level=='Well' else -v;v=v.clip(lower=0);h=h.assign(_rank=v[rank]).sort_values('_rank',ascending=False);h=h[h._rank>=threshold].head(top)
 if len(h):
  z=v.loc[h.index].to_numpy()[::-1];fig=go.Figure(go.Heatmap(x=metrics,y=h.Group.tolist()[::-1],z=z,colorscale='YlOrRd',text=np.round(z,1),texttemplate='%{text:.1f}'));fig.update_layout(template='plotly_white',height=max(440,min(1350,130+len(h)*34)),font={'family':font,'size':size});st.plotly_chart(fig,use_container_width=True)
  st.dataframe(h[['Group']+metrics],hide_index=True);st.download_button('⬇ Heatmap CSV',h[['Group']+metrics].to_csv(index=False),file_name='IIC_heatmap.csv')
 else:st.info('No gaps meet the threshold.')
with t6:
 a,b,c=st.columns(3);hier=a.selectbox('Hierarchy',['CPS → Reservoir → Well','Reservoir → CPS → Well','Reservoir → Well']);metric=b.selectbox('Colour based on',['Gap mbd','Agreed gap mbd','Gap %']);area=c.selectbox('Block size',['RMT_OE','WELL_CAPACITY','AGREED_TARGET'])
 selected=st.multiselect('Show reservoirs',sorted(d.Reservoir.dropna().unique()));tree=d if not selected else d[d.Reservoir.isin(selected)]
 a,b,c=st.columns(3);scheme=a.selectbox('Colour scale',list(SCALES2));mode=b.selectbox('Scale',['Linear','Logarithmic']);rev=c.checkbox('Reverse colours')
 a,b=st.columns(2);zmin=a.number_input('Legend minimum',min_value=0.,value=0.,step=1.);zmax=b.number_input('Legend maximum (0 = auto)',min_value=0.,value=0.,step=1.)
 if zmax>0 and zmax<=zmin:zmax=0.;st.warning('Using automatic maximum.')
 fig,td=tree_chart(tree,hier,metric,area,scheme,zmin,zmax,mode,rev,font,size);st.plotly_chart(fig,use_container_width=True)
 st.download_button('⬇ Treemap CSV',td.to_csv(index=False),file_name='IIC_treemap.csv')
with t7:
 st.subheader('🗺️ Well and Capacity Gap Maps')
 st.caption('All maps use EPSG:32638 (UTM zone 38N), converted to WGS84 longitude/latitude for display. Panels are outlines only.')
 cf=st.file_uploader('Coordinate register (.xlsx)',type=['xlsx'],key='coords');sf=st.file_uploader('Panel polygons (.zip with shp/shx/dbf, or .shp)',type=['zip','shp'],key='panels')
 polys=[]
 if sf:
  try:polys=shape_polygons(sf)
  except Exception as e:st.warning(f'Panel outline error: {e}')
 if cf is None:st.info('Upload coordinates to use maps. All other tabs remain available.')
 else:
  try:
   coords,cps=load_coords(cf.getvalue());mapped=coord_merge(d,coords);raw_mapped=mapped.copy();raw_cps=cps.copy();raw_polys=polys[:];mapped,cps,polys=project_map_inputs(mapped,cps,polys,32638);st.caption(f'{mapped.X.notna().sum()} of {len(mapped)} IIC rows matched to coordinates.')
   if mapped.X.notna().sum()==0:st.warning('No well matches. Check names in the coordinate register.')
   else:
    a,b,c=st.columns(3);mapview=a.selectbox('Map version',['Capacity bubbles','Gap colours','Contour','Saturation / full colour']);color=b.selectbox('Colour variable',['Gap','Well capacity']);only=c.checkbox('Show gaps only',value=False)
    a,b,c=st.columns(3);bubble=a.slider('Maximum bubble size',10,85,34);labels=b.checkbox('Well labels',False);density=c.slider('Contour resolution',15,90,40,5)
    cps_shape_col,cps_colour_col=st.columns(2)
    cps_shape=cps_shape_col.selectbox('CPS marker shape',['star','square'],index=0,key='maps_cps_shape',format_func=lambda x:'Star (★)' if x=='star' else 'Square (■)')
    cps_colour=cps_colour_col.color_picker('CPS marker colour',value='#2563EB',key='maps_cps_colour')
    map_region,map_res,map_cps=st.columns(3)
    region=map_region.selectbox('Area',['All','North','South'],key='map_region')
    rr=map_res.multiselect('Map reservoir',sorted(mapped.Reservoir.dropna().unique()),key='map_reservoir');cc=map_cps.multiselect('Map CPS',sorted(mapped.System.dropna().unique()),key='map_cps')
    mp=region_filter(mapped,region)
    if rr:mp=mp[mp.Reservoir.isin(rr)]
    if cc:mp=mp[mp.System.isin(cc)]
    # Main map now uses the real OpenStreetMap street basemap (not a blank Cartesian canvas).
    raw_mp=region_filter(raw_mapped,region)
    if rr:raw_mp=raw_mp[raw_mp.Reservoir.isin(rr)]
    if cc:raw_mp=raw_mp[raw_mp.System.isin(cc)]
    raw_cp=region_filter(raw_cps,region)
    if cc and len(raw_cp) and 'Name' in raw_cp:
     raw_cp=raw_cp[raw_cp.Name.astype(str).isin(cc)]
    st.markdown('#### Street-level well map')
    st.caption('Street and road detail is shown beneath the wells, CPS locations and panel outlines. Zoom and pan to inspect individual wells; hover for capacity and gap details.')
    try:
     street_fig=world_map(raw_mp,raw_cp,raw_polys,32638,bubble,only,font,size,labels,cps_shape=cps_shape,cps_colour=cps_colour)
     street_fig.update_layout(height=780)
     st.plotly_chart(street_fig,use_container_width=True)
     st.markdown('**Well capacity-gap legend** · 🟢 No gap (≤0.01 mbd) · 🟡 Low (0–5 mbd) · 🟠 Medium (5–15 mbd) · 🔴 High (>15 mbd)')
    except Exception as e:st.warning(f'Street basemap unavailable: {e}')
    # Keep the engineering-coordinate view for contour/surface analysis and spatial QC.
    if mapview in ['Contour','Saturation / full colour']:
     st.markdown('#### Engineering-coordinate contour view')
     local_fig,shown=local_map(raw_mp,raw_cp,raw_polys,mapview,bubble,color,labels,only,font,size,density,cps_shape,cps_colour)
     st.plotly_chart(local_fig,use_container_width=True)
     st.caption('Interpolated surface is an illustrative spatial estimate within the convex hull of selected wells, not measured reservoir saturation.')
    elif mapview in ['Capacity bubbles','Gap colours']:
     st.markdown('#### Engineering-coordinate view')
     local_fig,shown=local_map(raw_mp,raw_cp,raw_polys,mapview,bubble,color,labels,only,font,size,density,cps_shape,cps_colour)
     st.plotly_chart(local_fig,use_container_width=True)
    st.markdown('#### Aggregated gap map')
    agg=st.selectbox('Group by',['Reservoir','CPS','Manifold']);keys={'Reservoir':['Reservoir'],'CPS':['System'],'Manifold':['System','Facility Manifold']}[agg]
    data=shown.groupby(keys,as_index=False).agg(X=('X','mean'),Y=('Y','mean'),RMT_OE=('RMT_OE','sum'),WELL_CAPACITY=('WELL_CAPACITY','sum')) if len(shown) else pd.DataFrame()
    if len(data):
     data['Gap']=np.maximum(0,data.RMT_OE-data.WELL_CAPACITY);data['Label']=data[keys].astype(str).agg(' / '.join,axis=1)
     if only:data=data[data.Gap>0]
     fig=go.Figure();add_outlines(fig,polys)
     if len(data):fig.add_trace(go.Scatter(x=data.X,y=data.Y,mode='markers+text',text=data.Label,textposition='top center',customdata=np.stack([data.Gap,data.WELL_CAPACITY],axis=-1),hovertemplate='%{text}<br>Gap: %{customdata[0]:,.1f}<br>Capacity: %{customdata[1]:,.1f}<extra></extra>',marker={'size':np.clip(12+np.sqrt(data.Gap)*5,12,bubble),'color':data.Gap,'colorscale':SCALES2['Green → Red'],'showscale':True,'colorbar':{'title':'Gap mbd'}}))
     fig.update_layout(template='plotly_white',height=680,xaxis={'visible':False},yaxis={'visible':False,'scaleanchor':'x','scaleratio':1},font={'family':font,'size':size});st.plotly_chart(fig,use_container_width=True)
     st.caption('Aggregated marker locations are well-coordinate centroids. Gap = max(0, total RMT+OE − total well capacity), not the facility constraint.')
    st.download_button('⬇ Mapped wells CSV',mapped.to_csv(index=False),file_name='IIC_mapped_wells.csv')
  except Exception as e:st.error(f'Map error: {e}')
with t8:
 st.subheader('🔗 Well Connection | Reservoir → Well → Manifold → CPS')
 st.caption('Interactive connection sketch. Green means no capacity gap, amber a small deficit, and red a deficit above 10 mbd. Hover over nodes to see their gap.')
 c0,c1,c2,c3=st.columns(4)
 area=c0.selectbox('Area',['All','North','South'],key='conn_area')
 view=c1.selectbox('Connection view',['Reservoir → Well → Manifold → CPS','Well → Manifold → CPS'],key='conn_view')
 reservoir=c2.selectbox('Reservoir',['All']+sorted(d.Reservoir.dropna().unique()),key='conn_res')
 system=c3.selectbox('CPS',['All']+sorted(d.System.dropna().unique()),key='conn_cps')
 sub=region_filter(d,area)
 if reservoir!='All':sub=sub[sub.Reservoir==reservoir]
 if system!='All':sub=sub[sub.System==system]
 col1,col2=st.columns(2)
 min_gap=col1.number_input('Minimum well gap to show (mbd)',min_value=0.,value=0.,step=1.,key='conn_gap')
 top_wells=col2.slider('Maximum wells in sketch',10,200,45,5,key='conn_top')
 if len(sub):
  chart,meta=connection_chart(sub,g,view,min_gap,top_wells,font,size)
  if chart is None:st.info('No wells match the selected minimum gap.')
  else:
   st.plotly_chart(chart,use_container_width=True)
   st.markdown('**Capacity-gap legend** · 🟢 No gap (≤0.01) · 🟡 Low (0–5 mbd) · 🟠 Medium (5–15 mbd) · 🔴 High (>15 mbd)')
   st.markdown('#### Node deficits')
   st.dataframe(meta.sort_values('Gap mbd',ascending=False),hide_index=True,use_container_width=True)
   st.download_button('⬇ Download connection gaps',meta.to_csv(index=False),file_name='IIC_well_connections.csv',mime='text/csv')
 else:st.info('No matching connections.')
 st.caption('Well deficit = max(0, RMT+OE − well capacity). Manifold and CPS deficits are their respective shortfalls to RMT+OE. Connections reflect the Input Summary mapping; line widths reflect agreed target, not gap size. Facility deficits are calculated on the full selected IIC, not inferred from a truncated connection sketch.')


with t9:
 st.subheader('🗺️🔗 Well Connection + Geographic Map')
 st.caption('Side-by-side operational view: the existing well-connection Sankey is retained, with the corresponding wells and CPS facilities shown on a street-level map.')
 if 'raw_mapped' not in locals() or raw_mapped is None:
  st.info('Open the Maps tab and upload the well coordinate register and optional panel polygons first. The combined view reuses those same inputs.')
 else:
  c0,c1,c2,c3=st.columns(4)
  combo_area=c0.selectbox('Area',['All','North','South'],key='combo_area')
  conn_res=c1.selectbox('Reservoir', ['All']+sorted(d.Reservoir.dropna().unique()), key='combo_res')
  conn_sys=c2.selectbox('CPS', ['All']+sorted(d.System.dropna().unique()), key='combo_cps')
  combo_top=c3.slider('Maximum wells in connection view',10,200,45,5,key='combo_top')
  combo=region_filter(d,combo_area)
  if conn_res!='All':combo=combo[combo.Reservoir==conn_res]
  if conn_sys!='All':combo=combo[combo.System==conn_sys]
  combo_raw=region_filter(raw_mapped,combo_area)
  if conn_res!='All':combo_raw=combo_raw[combo_raw.Reservoir==conn_res]
  if conn_sys!='All':combo_raw=combo_raw[combo_raw.System==conn_sys]
  combo_cps=region_filter(raw_cps,combo_area)
  if conn_sys!='All' and len(combo_cps) and 'Name' in combo_cps:combo_cps=combo_cps[combo_cps.Name.astype(str)==conn_sys]
  st.markdown('#### Geographic map controls')
  mc1,mc2,mc3,mc4=st.columns(4)
  combo_map_view=mc1.selectbox('Map version',['Capacity bubbles','Gap colours','Contour','Saturation fill'],key='combo_map_version')
  combo_colour=mc2.selectbox('Fill / intensity colour',['Gap','Well capacity','RMT + OE'],key='combo_map_colour')
  combo_bubble=mc3.slider('Maximum bubble size',10,85,34,key='combo_bubble_size')
  combo_gap_only=mc4.checkbox('Show gaps only',value=False,key='combo_gap_only')
  mc5,mc6=st.columns(2)
  combo_labels=mc5.checkbox('Show well labels',False,key='combo_well_labels')
  combo_radius=mc6.slider('Contour / fill radius',8,60,28,key='combo_fill_radius')
  cps_shape_col,cps_colour_col=st.columns(2)
  combo_cps_shape=cps_shape_col.selectbox('CPS marker shape',['star','square'],index=0,key='combo_cps_shape',format_func=lambda x:'Star (★)' if x=='star' else 'Square (■)')
  combo_cps_colour=cps_colour_col.color_picker('CPS marker colour',value='#2563EB',key='combo_cps_colour')
  left,right=st.columns([1,1],gap='large')
  with left:
   st.markdown('#### Well → Manifold → CPS connections')
   combo_chart,combo_meta=connection_chart(combo,g,'Well → Manifold → CPS',0,combo_top,font,size)
   if combo_chart is not None:
    combo_chart.update_layout(height=720,margin=dict(t=35,l=12,r=12,b=20))
    st.plotly_chart(combo_chart,use_container_width=True)
   else:st.info('No connections available for this selection.')
   st.caption('Connection colours retain the same capacity-gap severity logic as the original Well Connection tab.')
  with right:
   st.markdown('#### Well locations')
   try:
    combo_map=world_map(combo_raw,combo_cps,raw_polys,32638,combo_bubble,combo_gap_only,font,size,combo_labels,
                        combo_map_view,combo_colour,combo_radius,combo_cps_shape,combo_cps_colour)
    combo_map.update_layout(height=720,margin=dict(t=10,b=10,l=10,r=10))
    st.plotly_chart(combo_map,use_container_width=True)
    st.caption('Gap legend: green = no gap; yellow = low (0–5 mbd); orange = medium (5–15 mbd); red = high (>15 mbd). Contour and saturation-fill modes are interpolated visual proxies from well data, not measured saturation.')
   except Exception as e:st.warning(f'Combined street map unavailable: {e}')
  if combo_chart is not None:
   with st.expander('Connection node gap details'):
    st.dataframe(combo_meta.sort_values('Gap mbd',ascending=False),hide_index=True,use_container_width=True)
    st.download_button('⬇ Download combined-view connection data',combo_meta.to_csv(index=False),file_name='IIC_connection_map_gaps.csv',mime='text/csv')


with st.expander('Definitions and limitations'):
 st.markdown('''- RMT_TARGET = RMT_OE × 0.86 for North CPS1–5, × 0.90 for South CPS6–7 by default. PWRI follows source CPS. Factors are editable.
- Well gap (Gap Table) = Agreed target − demand basis (RMT_OE or RMT Net) per manifold; it equals Gap 1 in the Gap Bridge. MF/CPS shortfalls use respective physical limits; CPS counted once.
- Flying Bricks: RMT+OE → agreed target → manifold → CPS → Final IIC. Shared facility allocations to reservoirs/manifolds are diagnostic.
- Maps use local X/Y coordinates unless a verified CRS is provided. Geographic basemap requires internet access in the running Streamlit environment.
- Gap-only filter hides zero-gap wells; the CPS stars and panel outlines remain. Contours are interpolated, not measured saturation.
- Shapefile polygon outlines must share the same coordinate system as the wells.
''')
