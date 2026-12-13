"""IIC Capacity Gap Studio: one IIC, optional local-grid mapping."""
import io, re, zipfile, tempfile, os
from html import escape
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
st.set_page_config(page_title='IIC Capacity Gap Studio',page_icon='💧',layout='wide')
st.markdown('<style>.block-container{padding-top:1rem;max-width:1750px}</style>',unsafe_allow_html=True)
st.title('💧 IIC Capacity Gap Studio')
st.caption('Single IIC | Reservoir → Well → Manifold → CPS | All rates mbd | Maps optional')
GROUPS=[(17,19,'CPS1'),(20,21,'CPS2'),(22,23,'CPS3'),(24,26,'CPS4'),(27,31,'CPS5'),(33,34,'CPS6'),(35,38,'CPS7'),(44,46,'PWRI1')]
DETAIL=['CPS','Manifold','RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','MF_CAPACITY','MF_RATE','CPS_CAPACITY','CPS_RATE','IIC','WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT','CPS_GAP_AGREED','CPS_GAP_RMT']
HEADERS=['CPS','Manifold','RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','Manifold Capacity','Manifold Injection Rate','Maximum CPS Capacity','CPS Injection Rate','IIC','Well Constraint to RMT+OE','MF Constraint to Agreed','MF Constraint to RMT+OE','CPS Constraint to Agreed','CPS Constraint to RMT+OE']
PALETTES={'Ocean':['#E96A56','#12A881','#20598B'],'Bold':['#F05D49','#11A96A','#153D67'],'Vivid':['#FF654B','#00BD91','#2151C5']}
SCALES={'Green → Yellow → Red':[[0,'#baf7c5'],[.35,'#f7ee75'],[.7,'#f5a14b'],[1,'#b51225']],'Rainbow':'Turbo','Reds':'Reds','Viridis':'Viridis','Plasma':'Plasma','Blue → Red':'RdBu_r'}
def norm_cps(v):
 s=str(v).strip().upper().replace('-','').replace(' ','');m=re.search(r'CPS0*(\d+)',s)
 return 'CPS'+str(int(m.group(1))) if m else s
def norm_mf(v):
 s=str(v).strip().upper()
 if 'PWRI' in s or '/PM' in s:return 'PWRI'
 if 'STATION' in s or '/SM' in s or s=='SM':return 'SM'
 m=re.search(r'FM\s*0*(\d+)',s)
 return 'FM'+m.group(1).zfill(2) if m else s
def well_key(v):
 s=str(v).strip().upper().replace('RU-','R-').replace(' ','')
 m=re.match(r'R-0*(\d+)([A-Z]*)$',s)
 return 'R-'+str(int(m.group(1)))+m.group(2) if m else s
@st.cache_data(show_spinner=False)
def load_iic(blob):
 book=pd.ExcelFile(io.BytesIO(blob),engine='openpyxl')
 if 'Input Summary' not in book.sheet_names:raise ValueError('Input Summary sheet missing')
 d=pd.read_excel(book,sheet_name='Input Summary',header=3,usecols='A:I')
 d.columns=['Well','Status','Reservoir','CPS','Manifold','RMT_OE','Well Constrained','Well Technical','AGREED_TARGET']
 d=d[d.Well.notna() & d.Reservoir.notna()].copy()
 d.Well=d.Well.astype(str).str.strip().str.upper();d.CPS=d.CPS.map(norm_cps);d.Manifold=d.Manifold.map(norm_mf)
 d.Status=d.Status.fillna('Unknown').astype(str)
 for col in ['RMT_OE','Well Constrained','Well Technical','AGREED_TARGET']:d[col]=pd.to_numeric(d[col],errors='coerce').fillna(0)/1000
 d['WELL_CAPACITY']=d['Well Constrained']
 d['System']=np.where(d.Manifold.eq('PWRI'),'PWRI1',d.CPS)
 d['Facility Manifold']=np.where(d.Manifold.eq('PWRI'),d.CPS+'_SM',d.Manifold)
 caps=[]
 if 'IIC Decision-Revised' in book.sheet_names:
  ws=pd.read_excel(book,sheet_name='IIC Decision-Revised',header=None)
  for start,end,cps in GROUPS:
   for row in range(start,end+1):
    if row>len(ws):continue
    z=ws.iloc[row-1];mf=norm_mf(z.iloc[13]) if len(z)>13 and pd.notna(z.iloc[13]) else ''
    if not mf or mf=='NAN':continue
    if cps=='PWRI1':mf='CPS'+str([1,4,5][row-44])+'_SM'
    caps.append({'CPS':cps,'Manifold':mf,'MF Capacity':pd.to_numeric(z.iloc[15],errors='coerce') if len(z)>15 else np.nan,'CPS Capacity':pd.to_numeric(z.iloc[10],errors='coerce') if row==start and len(z)>10 else np.nan})
 return d,pd.DataFrame(caps,columns=['CPS','Manifold','MF Capacity','CPS Capacity'])
def add_rmt_targets(d,north=.86,south=.90):
 d=d.copy()
 # PWRI wells retain their source CPS (not PWRI1) for north/south classification.
 d['RMT_TARGET']=d.RMT_OE*np.where(d.CPS.isin(['CPS6','CPS7']),south,north)
 return d
def build_gap(w,caps):
 d=w.copy();d['WELL_GAP']=np.minimum(0,d.WELL_CAPACITY-d.RMT_OE)
 m=d.groupby(['System','Facility Manifold'],as_index=False).agg(RMT_OE=('RMT_OE','sum'),RMT_TARGET=('RMT_TARGET','sum'),WELL_CAPACITY=('WELL_CAPACITY','sum'),AGREED_TARGET=('AGREED_TARGET','sum'),WELL_GAP=('WELL_GAP','sum')).rename(columns={'System':'CPS','Facility Manifold':'Manifold'})
 limits=caps.groupby(['CPS','Manifold'],as_index=False).agg({'MF Capacity':'max','CPS Capacity':'max'}) if len(caps) else pd.DataFrame(columns=['CPS','Manifold','MF Capacity','CPS Capacity'])
 m=m.merge(limits,on=['CPS','Manifold'],how='left',validate='one_to_one').rename(columns={'MF Capacity':'MF_CAPACITY','CPS Capacity':'CPS_CAPACITY'})
 m['MF_RATE']=np.minimum(m.AGREED_TARGET,m.MF_CAPACITY.fillna(np.inf));m['MF_GAP_AGREED']=-np.maximum(0,m.AGREED_TARGET-m.MF_CAPACITY.fillna(np.inf));m['MF_GAP_RMT']=-np.maximum(0,m.RMT_OE-m.MF_CAPACITY.fillna(np.inf))
 c=m.groupby('CPS',as_index=False).agg(available=('MF_RATE','sum'),agreed=('AGREED_TARGET','sum'),target=('RMT_OE','sum'))
 c=c.merge(limits.groupby('CPS',as_index=False)['CPS Capacity'].max().rename(columns={'CPS Capacity':'CPS_CAPACITY'}),on='CPS',how='left')
 c['CPS_RATE']=np.minimum(c.available,c.CPS_CAPACITY.fillna(np.inf));c['CPS_GAP_AGREED']=-np.maximum(0,c.agreed-c.CPS_CAPACITY.fillna(np.inf));c['CPS_GAP_RMT']=-np.maximum(0,c.target-c.CPS_CAPACITY.fillna(np.inf))
 m=m.drop(columns='CPS_CAPACITY').merge(c[['CPS','CPS_CAPACITY','CPS_RATE','CPS_GAP_AGREED','CPS_GAP_RMT']],on='CPS',how='left');m['IIC']=m.CPS_RATE
 order={name:i for i,(_,_,name) in enumerate(GROUPS)};m['_sort']=m.CPS.map(order).fillna(100)
 return m.sort_values(['_sort','Manifold']).drop(columns='_sort').reset_index(drop=True)
def totals(g):
 c=g.drop_duplicates('CPS');t={k:float(g[k].sum()) for k in ['RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','MF_RATE','WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT']}
 t.update({k:float(c[k].sum()) for k in ['CPS_RATE','IIC','CPS_GAP_AGREED','CPS_GAP_RMT']});t['MF_CAPACITY']=g.MF_CAPACITY.sum(min_count=1);t['CPS_CAPACITY']=c.CPS_CAPACITY.sum(min_count=1)
 return t
def visible(g):
 v=g[DETAIL].copy();dup=v.CPS.duplicated()
 for c in ['CPS_CAPACITY','CPS_RATE','IIC','CPS_GAP_AGREED','CPS_GAP_RMT']:v.loc[dup,c]=np.nan
 v.loc[dup,'CPS']='';return v
def gap_color(v):
 if pd.isna(v):return 'FFFFFF'
 if v<=-25:return 'BD4B16'
 if v<=-15:return 'DC7B22'
 if v<=-7:return 'FFC000'
 return 'E4F2D9' if v<0 else 'D9F0D0'
def html_gap(g,label,font='Arial',size=12):
 t=totals(g)
 css='''<style>body{font-family:FONT,sans-serif;color:#222}h3{font-size:19px}.wrap{overflow-x:auto}table{border-collapse:collapse;min-width:1500px;width:100%;font-size:SIZEpx}th,td{border:1px solid #aaa;padding:7px 6px;text-align:right}th{text-align:center;white-space:normal}td{white-space:nowrap}.center{text-align:center}.end td{border-bottom:2px solid #333}.total td{font-weight:bold;border-top:3px solid #333}.green{background:#e0efd5}.yellow{background:#f6c345}.orange{background:#c96525}</style>'''.replace('FONT',font).replace('SIZE',str(size))
 def cell(v,span=1,kind='',text=False):return f'<td class="{kind}"'+(f' rowspan="{span}"' if span>1 else '')+'>'+(escape(str(v)) if text else ('' if pd.isna(v) else f'{v:,.1f}'))+'</td>'
 def heat(v):return 'orange' if abs(v)>=20 else 'yellow' if abs(v)>=7 else 'green'
 top='<tr><th colspan="2"></th><th colspan="2">RESERVOIR</th><th colspan="2">WELL</th><th colspan="2">MANIFOLD</th><th colspan="2">CPS</th><th>FINAL INJ</th><th colspan="6">Capacity Gap_TABLE</th></tr>'
 heads=['CPS','Manifold','RMT_TARGET','RMT_OE','WELL_CAPACITY','AGREED_TARGET','Maximum Manifold Capacity','Manifold Injection Rate','Maximum CPS Capacity','CPS Injection Rate','IIC','High Gap','Well Constraint to RMT+OE','MF Shortfall to Agreed','MF Shortfall to RMT+OE','CPS Shortfall to Agreed','CPS Shortfall to RMT+OE']
 top+='<tr>'+''.join('<th>'+h+'</th>' for h in heads)+'</tr>';body=''
 for cps,part in g.groupby('CPS',sort=False):
  n=len(part)
  for i,(_,r) in enumerate(part.iterrows()):
   line=cell(cps,n,'center',True) if i==0 else ''
   line+=''.join([cell(r.Manifold,kind='center',text=True)]+[cell(r[k]) for k in ['RMT_TARGET','RMT_OE','WELL_CAPACITY','AGREED_TARGET','MF_CAPACITY','MF_RATE']])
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
 for a,b,title in [(1,2,''),(3,4,'RESERVOIR'),(5,6,'WELL'),(7,8,'MANIFOLD'),(9,10,'CPS'),(11,11,'FINAL_INJ'),(12,16,'Capacity Gap_TABLE')]:
  if a!=b:ws.merge_cells(start_row=1,start_column=a,end_row=1,end_column=b)
  ws.cell(1,a,title)
 for j,h in enumerate(HEADERS,1):ws.cell(2,j,h);ws.cell(2,j).alignment=Alignment(horizontal='center',wrap_text=True)
 ws.row_dimensions[2].height=75
 for i,(_,r) in enumerate(visible(g).iterrows(),3):
  for j,k in enumerate(DETAIL,1):
   v=r[k];c=ws.cell(i,j,None if pd.isna(v) else (str(v) if j<=2 else float(v)))
   if j>=12:c.fill=PatternFill('solid',fgColor=gap_color(v))
   if j>2:c.number_format='#,##0.0;[Red]-#,##0.0;0.0'
 for _,ids in g.groupby('CPS',sort=False).groups.items():
  first=min(ids)+3;last=max(ids)+3
  if last>first:
   for j in [1,9,10,11,15,16]:ws.merge_cells(start_row=first,start_column=j,end_row=last,end_column=j)
 end=len(g)+3;ws.cell(end,1,'TOTAL');ws.merge_cells(start_row=end,start_column=1,end_row=end,end_column=2)
 for j,k in enumerate(DETAIL[2:],3):ws.cell(end,j,float(totals(g)[k]))
 thin=Side(style='thin',color='555555')
 for row in ws:
  for cell in row:cell.border=Border(left=thin,right=thin,top=thin,bottom=thin)
 for j in range(1,17):ws.column_dimensions[get_column_letter(j)].width=22 if j>=12 else 16
 ws.freeze_panes='C3'
 for name,d in [('Well Data',wells),('Capacity Inputs',caps)]:
  sh=wb.create_sheet(name);sh.append(list(d.columns))
  for row in d.itertuples(index=False,name=None):sh.append([None if pd.isna(v) else v for v in row])
  sh.freeze_panes='A2';sh.auto_filter.ref=sh.dimensions
 out=io.BytesIO();wb.save(out);return out.getvalue()
def allocated_well_delivery(wells,g):
 w=wells.copy();keys=['System','Facility Manifold'];m=g.rename(columns={'CPS':'System','Manifold':'Facility Manifold'})
 w=w.merge(m[keys+['MF_RATE','CPS_RATE']],on=keys,how='left',validate='many_to_one')
 w['MF allocation']=(w.MF_RATE*w.AGREED_TARGET/w.groupby(keys).AGREED_TARGET.transform('sum').replace(0,np.nan)).fillna(0)
 w['CPS allocation']=(w['MF allocation']*w.CPS_RATE/w.groupby('System')['MF allocation'].transform('sum').replace(0,np.nan)).fillna(0)
 return w
def stages_for(w):return [float(w.RMT_OE.sum()),float(w.AGREED_TARGET.sum()),float(w['MF allocation'].sum()),float(w['CPS allocation'].sum()),float(w['CPS allocation'].sum())]
def flying_bricks(stages,title,font,size,palette):
 """Bright presentation-style waterfall with exact reconciliation."""
 first,agreed,mf,cps,final=stages;steps=[first,agreed-first,mf-agreed,cps-mf,final]
 loss,gain,blue=PALETTES[palette];total_loss=first-final;pct=100*total_loss/first if first else 0
 fig=go.Figure(go.Waterfall(x=['RMT + OE','Well / Agreed','Manifold','CPS','Final IIC'],measure=['absolute','relative','relative','relative','total'],y=steps,
   text=[f'{first:,.1f}']+[f'{v:+,.1f}' for v in steps[1:4]]+[f'{final:,.1f}'],textposition='outside',
   textfont={'size':max(size+5,17),'color':'#173F62'},decreasing={'marker':{'color':loss,'line':{'color':'#16314C','width':1.5}}},increasing={'marker':{'color':gain}},totals={'marker':{'color':blue,'line':{'color':'#16314C','width':1.5}}},connector={'line':{'color':'#A2B7C9','width':3}}))
 fig.update_layout(template='plotly_white',height=620,font={'family':font,'size':size+2},margin=dict(t=185,b=60,l=60,r=35),
   title={'text':f'<b>{escape(title.upper())} FLYING BRICKS</b><br><span style="font-size:18px;color:#67829A">Injection capacity reconciliation</span>','font':{'size':29,'color':'#173F62'},'x':.02},
   yaxis_title='Injection (mbd)',showlegend=False,plot_bgcolor='white')
 fig.add_annotation(xref='paper',yref='paper',x=.02,y=1.23,showarrow=False,xanchor='left',text=f'<b>{total_loss:,.1f} mbd reduction</b>',font={'size':27,'color':loss})
 fig.add_annotation(xref='paper',yref='paper',x=.53,y=1.23,showarrow=False,xanchor='left',text=f'{pct:.1f}% below RMT + OE',font={'size':20,'color':'#58718A'})
 fig.update_yaxes(gridcolor='#E7EDF3',zeroline=False);fig.update_xaxes(showgrid=True,gridcolor='#E7EDF3')
 return fig

def treemap(w,hierarchy,metric,area,scheme,zmin,zmax,mode,reverse,font,size):
 d=w.copy();d['Gap mbd']=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY);d['Agreed gap mbd']=np.maximum(0,d.RMT_OE-d.AGREED_TARGET)
 d['Gap %']=np.where(d.RMT_OE>0,100*d['Gap mbd']/d.RMT_OE,0);d['Shortfall']=d[metric];d['Area']=np.maximum(d[area],.01)
 path={'CPS → Reservoir → Well':['System','Reservoir','Well'],'Reservoir → CPS → Well':['Reservoir','System','Well'],'Reservoir → Well':['Reservoir','Well']}[hierarchy]
 d=d.groupby(path,as_index=False).agg({'Area':'sum','Shortfall':'sum','RMT_OE':'sum','WELL_CAPACITY':'sum','AGREED_TARGET':'sum'})
 scale=SCALES[scheme];scale=scale+'_r' if reverse and isinstance(scale,str) else ([[1-p,c] for p,c in reversed(scale)] if reverse else scale)
 tr=lambda v:np.log1p(np.maximum(np.asarray(v,dtype=float),0)) if mode=='Logarithmic' else np.asarray(v,dtype=float)
 maximum=max(zmin+.001,zmax if zmax>0 else float(d.Shortfall.max()));d['Colour']=tr(d.Shortfall)
 fig=px.treemap(d,path=[px.Constant('IIC')]+path,values='Area',color='Colour',color_continuous_scale=scale,range_color=[float(tr([zmin])[0]),float(tr([maximum])[0])],custom_data=['Shortfall','RMT_OE','WELL_CAPACITY','AGREED_TARGET'])
 fig.update_traces(textinfo='label',textfont={'size':size},marker={'line':{'width':1.5,'color':'white'}},hovertemplate='<b>%{label}</b><br>Gap: %{customdata[0]:,.1f}<br>RMT+OE: %{customdata[1]:,.1f}<br>Well capacity: %{customdata[2]:,.1f}<br>Agreed: %{customdata[3]:,.1f}<extra></extra>')
 ticks=np.linspace(zmin,maximum,6)
 fig.update_layout(template='plotly_white',height=950,font={'family':font,'size':size},margin=dict(t=30,l=5,r=5,b=5),coloraxis_colorbar=dict(title=metric,tickvals=tr(ticks).tolist(),ticktext=[f'{v:,.1f}' for v in ticks]))
 return fig,d

# Optional map input. Coordinates are local rectangular X/Y, NOT assumed latitude/longitude.
@st.cache_data(show_spinner=False)
def load_coordinates(blob):
 book=pd.ExcelFile(io.BytesIO(blob),engine='openpyxl')
 if 'WellCorrds' in book.sheet_names:
  w=pd.read_excel(book,sheet_name='WellCorrds')
 else:
  w=pd.read_excel(book,sheet_name=book.sheet_names[0])
 cols={str(c).strip().lower():c for c in w.columns}
 name=next((cols[k] for k in ['wellname','well','well name'] if k in cols),None)
 if name is None or 'x' not in cols or 'y' not in cols:raise ValueError('Coordinates require WELLNAME (or Well), X and Y columns.')
 w=w.rename(columns={name:'Well',cols['x']:'X',cols['y']:'Y'});w['Key']=w.Well.map(well_key)
 w['X']=pd.to_numeric(w.X,errors='coerce');w['Y']=pd.to_numeric(w.Y,errors='coerce');w=w.dropna(subset=['X','Y'])
 w=w.drop_duplicates('Key')
 cps=pd.read_excel(book,sheet_name='CPS Coordinates') if 'CPS Coordinates' in book.sheet_names else pd.DataFrame(columns=['Name','X','Y'])
 return w,cps

def read_shape(uploaded):
 """Read zipped .shp+.shx+.dbf or a standalone .shp (where no sidecars needed)."""
 import shapefile
 blob=uploaded.getvalue();name=uploaded.name.lower()
 if name.endswith('.zip'):
  with zipfile.ZipFile(io.BytesIO(blob)) as z:
   names=z.namelist();shps=[n for n in names if n.lower().endswith('.shp')]
   if not shps:raise ValueError('ZIP must contain a .shp file.')
   shp=shps[0];base=shp[:-4];shx=next((n for n in names if n.lower()==(base+'.shx').lower()),None);dbf=next((n for n in names if n.lower()==(base+'.dbf').lower()),None)
   reader=shapefile.Reader(shp=io.BytesIO(z.read(shp)),shx=io.BytesIO(z.read(shx)) if shx else None,dbf=io.BytesIO(z.read(dbf)) if dbf else None)
 else:reader=shapefile.Reader(shp=io.BytesIO(blob))
 shapes=[]
 for shape in reader.shapes():
  points=shape.points;parts=list(shape.parts)+[len(points)]
  for a,b in zip(parts[:-1],parts[1:]):
   if b-a>=2:shapes.append(points[a:b])
 return shapes

def map_points(wells,coords):
 m=wells.copy();m['Key']=m.Well.map(well_key)
 return m.merge(coords[['Key','X','Y']],on='Key',how='left',validate='many_to_one')
def geo_plot(points,cps,shapes,metric,mode='Bubble',colorby='Capacity gap',font='Arial',size=13,showlabels=False):
 d=points.dropna(subset=['X','Y']).copy()
 d['Gap']=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY)
 d['Colour']=d['Gap'] if colorby=='Capacity gap' else d.WELL_CAPACITY
 fig=go.Figure()
 for polygon in shapes:
  xx=[p[0] for p in polygon];yy=[p[1] for p in polygon]
  fig.add_trace(go.Scatter(x=xx+[xx[0]],y=yy+[yy[0]],mode='lines',fill='toself',fillcolor='rgba(105,155,190,.09)',line={'color':'#4B7C99','width':1.3},name='Panel boundary',hoverinfo='skip',showlegend=False))
 if len(d):
  maxcap=max(float(d.WELL_CAPACITY.max()),.01)
  if mode=='Bubble':bubble=9+39*np.sqrt(np.maximum(d.WELL_CAPACITY,0)/maxcap)
  else:bubble=np.full(len(d),14.)
  custom=np.stack([d.Reservoir.astype(str),d.CPS.astype(str),d.WELL_CAPACITY,d.RMT_OE,d.Gap],axis=-1)
  fig.add_trace(go.Scatter(x=d.X,y=d.Y,mode='markers+text' if showlabels else 'markers',text=d.Well if showlabels else None,textposition='top center',name='Wells',
    customdata=custom,hovertemplate='<b>%{text}</b><br>Reservoir: %{customdata[0]}<br>CPS: %{customdata[1]}<br>Well capacity: %{customdata[2]:,.1f} mbd<br>RMT+OE: %{customdata[3]:,.1f} mbd<br>Gap: %{customdata[4]:,.1f} mbd<extra></extra>',
    marker={'size':bubble,'color':d.Colour,'colorscale':'RdYlGn_r' if colorby=='Capacity gap' else 'Viridis','showscale':True,'colorbar':{'title':'Gap (mbd)' if colorby=='Capacity gap' else 'Well capacity (mbd)'},'line':{'width':.7,'color':'#29475D'},'opacity':.83}))
 if len(cps):
  cp=cps.copy();cp['X']=pd.to_numeric(cp.X,errors='coerce');cp['Y']=pd.to_numeric(cp.Y,errors='coerce');cp=cp.dropna(subset=['X','Y'])
  fig.add_trace(go.Scatter(x=cp.X,y=cp.Y,mode='markers+text',text=cp.Name,textposition='top center',name='CPS',hovertemplate='%{text}<extra></extra>',marker={'symbol':'star','size':21,'color':'#F9A826','line':{'color':'#1A3A52','width':2}}))
 fig.update_layout(template='plotly_white',height=780,font={'family':font,'size':size},xaxis_title='Local X',yaxis_title='Local Y',legend={'orientation':'h'},margin=dict(l=30,r=30,t=45,b=40))
 fig.update_yaxes(scaleanchor='x',scaleratio=1);return fig

with st.sidebar:
 st.header('📁 IIC workbook');uploaded=st.file_uploader('Full IIC workbook (.xlsx)',type=['xlsx'])
 st.divider();st.subheader('RMT Target factors');north=st.number_input('North (CPS1–5)',value=.86,min_value=0.,max_value=2.,step=.01);south=st.number_input('South (CPS6–7)',value=.90,min_value=0.,max_value=2.,step=.01)
 st.divider();st.subheader('🎨 Appearance');font=st.selectbox('Font',['Arial','Verdana','Tahoma','Georgia','Trebuchet MS']);size=st.slider('Chart font size',10,20,13);palette=st.selectbox('Flying Bricks palette',list(PALETTES))
if uploaded is None:st.info('Upload a full IIC workbook. Map coordinates and panel shapefiles are optional.');st.stop()
try:wells,caps=load_iic(uploaded.getvalue());wells=add_rmt_targets(wells,north,south)
except Exception as e:st.error(f'Unable to read IIC: {e}');st.stop()
with st.sidebar:
 st.subheader('Facility capacities (editable)');caps=st.data_editor(caps,num_rows='dynamic',hide_index=True,use_container_width=True)
 for c in ['MF Capacity','CPS Capacity']:caps[c]=pd.to_numeric(caps[c],errors='coerce')
 st.caption('Missing capacity means unconstrained, not zero.')
with st.expander('Filters'):
 a,b,c=st.columns(3);reservoirs=a.multiselect('Reservoir',sorted(wells.Reservoir.dropna().unique()));systems=b.multiselect('CPS / system',sorted(wells.System.dropna().unique()));manifolds=c.multiselect('Manifold',sorted(wells['Facility Manifold'].dropna().unique()))
d=wells.copy()
if reservoirs:d=d[d.Reservoir.isin(reservoirs)]
if systems:d=d[d.System.isin(systems)]
if manifolds:d=d[d['Facility Manifold'].isin(manifolds)]
if d.empty:st.warning('No matching wells');st.stop()
g=build_gap(d,caps);t=totals(g)
if reservoirs or systems or manifolds:st.warning('Filtered wells are assessed against full facility limits; clear filters for full-system results.')
if g.MF_CAPACITY.isna().any() or g.CPS_CAPACITY.isna().any():st.warning('Some facility limits are missing and treated as unconstrained.')
for col,(name,val) in zip(st.columns(5),[('RMT + OE',t['RMT_OE']),('RMT target',t['RMT_TARGET']),('Well capacity',t['WELL_CAPACITY']),('Agreed target',t['AGREED_TARGET']),('Final IIC',t['IIC'])]):col.metric(name,f'{val:,.1f} mbd')
tab1,tab2,tab3,tab4,tab5,tab6,tab7=st.tabs(['📋 Capacity Gap TABLE','🧱 Flying Bricks','📊 Bottleneck Explorer','🔎 Well Explorer','🔥 Gap Heatmap','🟩 Well Treemap','🗺️ Maps'])
with tab1:
 label=st.text_input('Gap analysis date',value='2027-12-31');html=html_gap(g,label,font,size)
 components.html(html,height=min(1100,180+len(g)*38),scrolling=True)
 st.download_button('⬇ Download HTML Gap Table',html,file_name='IIC_Gap_Table.html',mime='text/html')
 st.download_button('⬇ Download formatted Gap TABLE (Excel)',export_excel(g,d,caps),file_name='IIC_Capacity_Gap_TABLE.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
 st.caption(f'RMT_TARGET = RMT_OE × {north:.2f} for CPS1–5, × {south:.2f} for CPS6–7; PWRI uses its original source CPS.')
with tab2:
 level=st.radio('Flying Bricks for',['All IIC','CPS','Manifold','Reservoir'],horizontal=True)
 alloc=allocated_well_delivery(d,g)
 if level=='All IIC':sub=alloc;title='IIC'
 elif level=='CPS':choice=st.selectbox('Choose CPS',sorted(alloc.System.unique()));sub=alloc[alloc.System==choice];title=choice
 elif level=='Manifold':
  choices=sorted((alloc.System+' / '+alloc['Facility Manifold']).unique());choice=st.selectbox('Choose manifold',choices);sub=alloc[(alloc.System+' / '+alloc['Facility Manifold'])==choice];title=choice
 else:choice=st.selectbox('Choose reservoir',sorted(alloc.Reservoir.unique()));sub=alloc[alloc.Reservoir==choice];title=choice
 stages=stages_for(sub);st.plotly_chart(flying_bricks(stages,title,font,size,palette),use_container_width=True)
 st.info(f'Well capacity: {sub.WELL_CAPACITY.sum():,.1f} mbd | RMT+OE: {stages[0]:,.1f} | Agreed: {stages[1]:,.1f} | Manifold: {stages[2]:,.1f} | Final IIC: {stages[-1]:,.1f}')
 if level!='All IIC':st.caption('Shared manifold/CPS delivery is allocated proportionally by agreed target. Diagnostic allocation, not a separately approved IIC.')
with tab3:
 basis=st.radio('Constraint benchmark',['RMT + OE','Agreed target'],horizontal=True);mc='MF_GAP_RMT' if basis=='RMT + OE' else 'MF_GAP_AGREED';cc='CPS_GAP_RMT' if basis=='RMT + OE' else 'CPS_GAP_AGREED'
 mf=g[['CPS','Manifold',mc]].copy();mf['Shortfall']=-mf[mc];mf['Group']=mf.CPS+' / '+mf.Manifold
 st.plotly_chart(px.bar(mf,x='Group',y='Shortfall',color='CPS',title='Manifold capacity shortfall',template='plotly_white'),use_container_width=True)
 cp=g.drop_duplicates('CPS')[['CPS',cc]].copy();cp['Shortfall']=-cp[cc]
 st.plotly_chart(px.bar(cp,x='CPS',y='Shortfall',title='CPS capacity shortfall',template='plotly_white'),use_container_width=True)
 st.dataframe(mf[mf.Shortfall>0].sort_values('Shortfall',ascending=False)[['CPS','Manifold','Shortfall']],hide_index=True,use_container_width=True)
with tab4:
 wd=d.assign(Well_Gap=np.minimum(0,d.WELL_CAPACITY-d.RMT_OE));well=st.selectbox('Choose well',sorted(wd.Well.unique()))
 st.dataframe(wd[wd.Well==well],hide_index=True,use_container_width=True)
 st.dataframe(wd.sort_values('Well_Gap').head(30)[['Well','Reservoir','System','Facility Manifold','RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','Well_Gap']],hide_index=True,use_container_width=True)
with tab5:
 level=st.selectbox('Heatmap level',['CPS','Manifold','Well'])
 wellgap=d.assign(Well_Gap=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY))
 if level=='Well':heat=wellgap.groupby(['System','Facility Manifold','Well'],as_index=False)['Well_Gap'].sum();heat['Group']=heat.System+' / '+heat['Facility Manifold']+' / '+heat.Well;metrics=['Well_Gap']
 elif level=='Manifold':heat=g.copy();heat['Group']=heat.CPS+' / '+heat.Manifold;metrics=['WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT']
 else:heat=g.groupby('CPS',as_index=False).agg({'WELL_GAP':'sum','MF_GAP_AGREED':'sum','MF_GAP_RMT':'sum','CPS_GAP_AGREED':'first','CPS_GAP_RMT':'first'}).rename(columns={'CPS':'Group'});metrics=['WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT','CPS_GAP_AGREED','CPS_GAP_RMT']
 rank=st.selectbox('Rank by',metrics);top=st.slider('Maximum rows',5,150,40,5);threshold=st.number_input('Minimum shortfall',0.,10000.,.1,1.)
 values=heat[metrics].copy()
 if level!='Well':values=-values
 values=values.clip(lower=0);heat=heat.assign(_rank=values[rank]).sort_values('_rank',ascending=False);heat=heat[heat._rank>=threshold].head(top)
 if len(heat):
  z=values.loc[heat.index].to_numpy()[::-1];fig=go.Figure(go.Heatmap(x=metrics,y=heat.Group.tolist()[::-1],z=z,colorscale='YlOrRd',text=np.round(z,1),texttemplate='%{text:.1f}'))
  fig.update_layout(template='plotly_white',height=max(440,min(1350,130+len(heat)*34)),font={'family':font,'size':size},yaxis={'automargin':True},xaxis={'side':'top'});st.plotly_chart(fig,use_container_width=True)
  st.dataframe(heat[['Group']+metrics],hide_index=True,use_container_width=True)
  st.download_button('⬇ Download heatmap data',heat[['Group']+metrics].to_csv(index=False),file_name='IIC_heatmap.csv',mime='text/csv')
 else:st.info('No gaps meet the threshold.')
with tab6:
 st.subheader('🟩 Well Capacity Gap Treemap')
 a,b,c=st.columns(3);hierarchy=a.selectbox('Hierarchy',['CPS → Reservoir → Well','Reservoir → CPS → Well','Reservoir → Well']);metric=b.selectbox('Colour based on',['Gap mbd','Agreed gap mbd','Gap %']);area=c.selectbox('Block size',['RMT_OE','WELL_CAPACITY','AGREED_TARGET'])
 selected=st.multiselect('Show reservoirs',sorted(d.Reservoir.dropna().unique()));tree=d if not selected else d[d.Reservoir.isin(selected)]
 a,b,c=st.columns(3);scheme=a.selectbox('Colour scale',list(SCALES));mode=b.selectbox('Scale adjustment',['Linear','Logarithmic']);reverse=c.checkbox('Reverse colours')
 a,b=st.columns(2);zmin=a.number_input('Legend minimum',min_value=0.,value=0.,step=1.);zmax=b.number_input('Legend maximum (0 = automatic)',min_value=0.,value=0.,step=1.)
 if zmax>0 and zmax<=zmin:st.warning('Maximum must exceed minimum; using automatic maximum.');zmax=0.
 fig,treedata=treemap(tree,hierarchy,metric,area,scheme,zmin,zmax,mode,reverse,font,size)
 st.plotly_chart(fig,use_container_width=True)
 st.caption('Continuous colour legend shows gap magnitude. Darker red represents larger gaps with red-ending palettes. Block area is the selected injection rate.')
 st.download_button('⬇ Download treemap data',treedata.to_csv(index=False),file_name='IIC_reservoir_treemap.csv',mime='text/csv')
with tab7:
 st.subheader('🗺️ Well Location and Capacity Gap Maps')
 st.caption('Optional local-coordinate maps. Upload the coordinate register to plot wells and CPS. Upload panel polygons as a ZIP containing .shp/.shx/.dbf (and .prj if available), or a standalone .shp. No manifold markers.')
 coord_file=st.file_uploader('Coordinate register (.xlsx)',type=['xlsx'],key='coord_upload')
 shape_file=st.file_uploader('Panel shapefile (.zip preferred, or .shp)',type=['zip','shp'],key='shape_upload')
 shapes=[]
 if shape_file:
  try:shapes=read_shape(shape_file)
  except Exception as e:st.warning(f'Could not read panel shapefile: {e}')
 if coord_file is None:st.info('Upload coordinates to enable maps. All other tabs work without them.')
 else:
  try:
   coord,cps=load_coordinates(coord_file.getvalue());mapped=map_points(d,coord)
   found=mapped.X.notna().sum();st.success(f'Matched {found} of {len(mapped)} IIC well rows to coordinates.')
   if found==0:st.warning('No matching well names. Check WELLNAME identifiers in the coordinate register.')
   else:
    mode=st.radio('Map view',['Capacity bubbles','Capacity gap colours'],horizontal=True)
    a,b,c=st.columns(3);res=a.multiselect('Map reservoirs',sorted(mapped.Reservoir.dropna().unique()));sys=b.multiselect('Map CPS',sorted(mapped.System.dropna().unique()));labels=c.checkbox('Show well labels',value=False)
    mp=mapped.copy()
    if res:mp=mp[mp.Reservoir.isin(res)]
    if sys:mp=mp[mp.System.isin(sys)]
    colorby=st.selectbox('Bubble colour',['Capacity gap','Well capacity'],index=0 if mode=='Capacity gap colours' else 1)
    fig=geo_plot(mp,cps,shapes,'WELL_CAPACITY',mode='Bubble' if mode=='Capacity bubbles' else 'Fixed',colorby=colorby,font=font,size=size,showlabels=labels)
    st.plotly_chart(fig,use_container_width=True)
    st.caption('Bubble area represents well capacity in bubble mode. Red means larger well capacity shortfall in gap-colour mode; green indicates no gap. CPS positions are yellow stars. Coordinates are shown on local X/Y axes, not a geographic basemap.')
    st.markdown('#### Reservoir / CPS / Manifold gap map')
    group=st.selectbox('Gap aggregation',['Reservoir','CPS','Manifold'],key='map_group')
    if group=='Reservoir':keys=['Reservoir']
    elif group=='CPS':keys=['System']
    else:keys=['System','Facility Manifold']
    grouped=mp.groupby(keys,as_index=False).agg(X=('X','mean'),Y=('Y','mean'),RMT_OE=('RMT_OE','sum'),WELL_CAPACITY=('WELL_CAPACITY','sum'))
    grouped['Gap']=np.maximum(0,grouped.RMT_OE-grouped.WELL_CAPACITY)
    grouped['Label']=grouped[keys].astype(str).agg(' / '.join,axis=1)
    f2=go.Figure()
    for poly in shapes:
     xx=[p[0] for p in poly];yy=[p[1] for p in poly]
     f2.add_trace(go.Scatter(x=xx+[xx[0]],y=yy+[yy[0]],mode='lines',fill='toself',fillcolor='rgba(120,170,195,.08)',line={'color':'#7798A7'},hoverinfo='skip',showlegend=False))
    f2.add_trace(go.Scatter(x=grouped.X,y=grouped.Y,mode='markers+text',text=grouped.Label,textposition='top center',customdata=np.stack([grouped.Gap,grouped.WELL_CAPACITY],axis=-1),hovertemplate='%{text}<br>Capacity gap: %{customdata[0]:,.1f} mbd<br>Well capacity: %{customdata[1]:,.1f} mbd<extra></extra>',marker={'size':np.clip(12+np.sqrt(grouped.Gap)*5,12,65),'color':grouped.Gap,'colorscale':[[0,'#31B96A'],[.01,'#C9EEC8'],[.35,'#F7C96B'],[1,'#B9142B']],'showscale':True,'colorbar':{'title':'Gap mbd'},'line':{'color':'white','width':1}}))
    if len(cps):f2.add_trace(go.Scatter(x=cps.X,y=cps.Y,mode='markers+text',text=cps.Name,textposition='top center',name='CPS',marker={'symbol':'star','size':20,'color':'#F8AC30','line':{'color':'#173F62','width':1.5}}))
    f2.update_layout(template='plotly_white',height=760,font={'family':font,'size':size},xaxis_title='Local X',yaxis_title='Local Y');f2.update_yaxes(scaleanchor='x',scaleratio=1)
    st.plotly_chart(f2,use_container_width=True)
    st.caption('Aggregated gap = max(0, sum RMT+OE − sum well capacity). Group markers use the centroid of matched well coordinates, not physical CPS/manifold positions.')
    st.download_button('⬇ Download mapped well data',mapped.to_csv(index=False),file_name='IIC_well_map_data.csv',mime='text/csv')
  except Exception as e:st.error(f'Map input error: {e}')
with st.expander('Calculation definitions and mapping limitations'):
 st.markdown('''- RMT_TARGET = RMT_OE × North/South factor. Source CPS1–5 are North, CPS6–7 South. PWRI wells use their source CPS.
- Well constraint = min(0, Well Capacity − RMT+OE), calculated per well.
- Manifold injection = min(sum agreed target, manifold capacity); CPS injection = min(sum manifold injection, CPS capacity).
- Missing facility limits are unbounded and flagged. CPS constraints are counted once per CPS.
- Flying Bricks use RMT+OE → agreed target → manifold → CPS → final IIC, with exact reconciliation.
- Reservoir/manifold Flying Bricks proportionally allocate shared capacity. This is a diagnostic allocation.
- Maps use local X/Y coordinates; shapefile must share the same coordinate system. A .prj alone does not guarantee alignment. The optional coordinate register does not provide panel polygons.
- Group gap map uses well-level capacity aggregation and is not the same as physical manifold or CPS facility capacity shortfall.
''')
