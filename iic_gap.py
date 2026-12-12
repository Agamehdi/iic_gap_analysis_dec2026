"""IIC Capacity Gap Studio: one workbook, reservoir/CPS/manifold drilldowns."""
import io,re
from html import escape
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils import get_column_letter
st.set_page_config(page_title='IIC Capacity Gap Studio',page_icon='💧',layout='wide')
st.title('💧 IIC Capacity Gap Studio')
st.caption('Single IIC | Well → Manifold → CPS → Final IIC | mbd')
GROUPS=[(17,19,'CPS1'),(20,21,'CPS2'),(22,23,'CPS3'),(24,26,'CPS4'),(27,31,'CPS5'),(33,34,'CPS6'),(35,38,'CPS7'),(44,46,'PWRI1')]
PALETTES={'Ocean':['#D65B4A','#239A74','#27639B'],'Executive':['#BB3E51','#16856F','#263E63'],'High contrast':['#C62828','#007E48','#173F9C']}
DETAIL=['CPS','Manifold','RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','MF_CAPACITY','MF_RATE','CPS_CAPACITY','CPS_RATE','IIC','WELL_GAP','MF_GAP_AGREED','MF_GAP_RMT','CPS_GAP_AGREED','CPS_GAP_RMT']
HEADERS=['CPS','Manifold','RMT_OE','RMT_TARGET','WELL_CAPACITY','AGREED_TARGET','Manifold Capacity','Manifold Injection Rate','Maximum CPS Capacity','CPS Injection Rate','IIC','Well Constraint to RMT+OE','MF Constraint to Agreed','MF Constraint to RMT+OE','CPS Constraint to Agreed','CPS Constraint to RMT+OE']
def norm_cps(v):
 s=str(v).strip().upper().replace('-','').replace(' ','');m=re.search(r'CPS0*(\d+)',s)
 return 'CPS'+str(int(m.group(1))) if m else s
def norm_mf(v):
 s=str(v).strip().upper()
 if 'PWRI' in s or '/PM' in s:return 'PWRI'
 if 'STATION' in s or '/SM' in s or s=='SM':return 'SM'
 m=re.search(r'FM\s*0*(\d+)',s)
 return 'FM'+m.group(1).zfill(2) if m else s
@st.cache_data(show_spinner=False)
def load_iic(blob):
 book=pd.ExcelFile(io.BytesIO(blob),engine='openpyxl')
 if 'Input Summary' not in book.sheet_names:raise ValueError('Input Summary sheet missing')
 d=pd.read_excel(book,sheet_name='Input Summary',header=3,usecols='A:I')
 d.columns=['Well','Status','Reservoir','CPS','Manifold','RMT_OE','Well Constrained','Well Technical','AGREED_TARGET']
 d=d[d.Well.notna()&d.Reservoir.notna()].copy();d.Well=d.Well.astype(str).str.strip().str.upper()
 d.CPS=d.CPS.map(norm_cps);d.Manifold=d.Manifold.map(norm_mf);d.Status=d.Status.fillna('Unknown').astype(str)
 for c in ['RMT_OE','Well Constrained','Well Technical','AGREED_TARGET']:d[c]=pd.to_numeric(d[c],errors='coerce').fillna(0)/1000
 d['WELL_CAPACITY']=d['Well Constrained'];d['RMT_TARGET']=0.
 if 'RMT' in book.sheet_names:
  r=pd.read_excel(book,sheet_name='RMT');r.columns=[str(c).strip() for c in r.columns]
  if 'Well' in r:
   r=r[r.Well.notna()].copy();r.Well=r.Well.astype(str).str.strip().str.upper()
   col=next((c for c in r if 'IIC_RMT Rate' in c),None)
   if col:d['RMT_TARGET']=d.Well.map(pd.to_numeric(r[col],errors='coerce').groupby(r.Well).sum()/1000).fillna(0)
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
def build_gap(w,caps):
 d=w.copy();d['WELL_GAP']=np.minimum(0,d.WELL_CAPACITY-d.RMT_OE)
 m=d.groupby(['System','Facility Manifold'],as_index=False).agg(RMT_OE=('RMT_OE','sum'),RMT_TARGET=('RMT_TARGET','sum'),WELL_CAPACITY=('WELL_CAPACITY','sum'),AGREED_TARGET=('AGREED_TARGET','sum'),WELL_GAP=('WELL_GAP','sum')).rename(columns={'System':'CPS','Facility Manifold':'Manifold'})
 limits=caps.groupby(['CPS','Manifold'],as_index=False).agg({'MF Capacity':'max','CPS Capacity':'max'}) if len(caps) else pd.DataFrame(columns=['CPS','Manifold','MF Capacity','CPS Capacity'])
 m=m.merge(limits,on=['CPS','Manifold'],how='left',validate='one_to_one').rename(columns={'MF Capacity':'MF_CAPACITY','CPS Capacity':'CPS_CAPACITY'})
 m['MF_RATE']=np.minimum(m.AGREED_TARGET,m.MF_CAPACITY.fillna(np.inf))
 m['MF_GAP_AGREED']=-np.maximum(0,m.AGREED_TARGET-m.MF_CAPACITY.fillna(np.inf));m['MF_GAP_RMT']=-np.maximum(0,m.RMT_OE-m.MF_CAPACITY.fillna(np.inf))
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
 v=g[DETAIL].copy();duplicate=v.CPS.duplicated()
 for c in ['CPS_CAPACITY','CPS_RATE','IIC','CPS_GAP_AGREED','CPS_GAP_RMT']:v.loc[duplicate,c]=np.nan
 v.loc[duplicate,'CPS']='';return v
def gap_color(v):
 if pd.isna(v):return 'FFFFFF'
 if v<=-25:return 'BD4B16'
 if v<=-15:return 'DC7B22'
 if v<=-7:return 'FFC000'
 return 'E4F2D9' if v<0 else 'D9F0D0'
def html_gap(g,label,font='Arial',font_size=12):
 t=totals(g)
 css='''<style>body{font-family:FONT,sans-serif;color:#222}h3{font-size:19px}.wrap{overflow-x:auto}table{border-collapse:collapse;min-width:1500px;width:100%;font-size:SIZEpx}th,td{border:1px solid #aaa;padding:7px 6px;text-align:right}th{text-align:center;white-space:normal}td{white-space:nowrap}.center{text-align:center}.end td{border-bottom:2px solid #333}.total td{font-weight:bold;border-top:3px solid #333}.green{background:#e0efd5}.yellow{background:#f6c345}.orange{background:#c96525}</style>'''.replace('FONT',font).replace('SIZE',str(font_size))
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
def waterfall(stages,title,font,size,palette):
 changes=[stages[0]]+[stages[i]-stages[i-1] for i in range(1,4)]+[stages[4]];loss,gain,final=PALETTES[palette]
 fig=go.Figure(go.Waterfall(x=['RMT + OE','Agreed target','Manifold','CPS','Final IIC'],measure=['absolute','relative','relative','relative','total'],y=changes,text=[f'{stages[0]:,.1f}']+[f'{v:+,.1f}' for v in changes[1:4]]+[f'{stages[-1]:,.1f}'],textposition='outside',decreasing={'marker':{'color':loss}},increasing={'marker':{'color':gain}},totals={'marker':{'color':final}}))
 fig.update_layout(template='plotly_white',title=title,height=500,font={'family':font,'size':size},yaxis_title='mbd');return fig
SCALES={'Green → Yellow → Red':[[0,'#baf7c5'],[.35,'#f7ee75'],[.7,'#f5a14b'],[1,'#b51225']],'Rainbow':[[0,'#2467bf'],[.2,'#25b8d3'],[.4,'#43c963'],[.6,'#f3e447'],[.8,'#f58d32'],[1,'#bb1833']],'Blue → Red':[[0,'#cce9fc'],[.35,'#76a9d8'],[.6,'#f3d39c'],[.8,'#f48b62'],[1,'#a91429']],'Yellow → Red':[[0,'#fff7b2'],[.4,'#fbc665'],[.7,'#f47c40'],[1,'#9d0d26']],'Viridis':'Viridis','Turbo':'Turbo','Plasma':'Plasma','Reds':'Reds'}
def colored_treemap(w,grouping,metric,area_basis,font,size,scheme,zmin,zmax,mode,reverse):
 d=w.copy();d['Gap mbd']=np.maximum(0,d.RMT_OE-d.WELL_CAPACITY);d['Agreed gap mbd']=np.maximum(0,d.RMT_OE-d.AGREED_TARGET)
 d['Gap %']=np.where(d.RMT_OE>0,100*d['Gap mbd']/d.RMT_OE,0);d['Shortfall']=d[metric];d['Area']=np.maximum(d[area_basis],.01)
 path={'CPS → Reservoir → Well':['System','Reservoir','Well'],'Reservoir → CPS → Well':['Reservoir','System','Well'],'Reservoir → Well':['Reservoir','Well']}[grouping]
 d=d.groupby(path,as_index=False).agg({'Area':'sum','Shortfall':'sum','RMT_OE':'sum','WELL_CAPACITY':'sum','AGREED_TARGET':'sum'})
 scale=SCALES[scheme]
 if reverse:scale=scale+'_r' if isinstance(scale,str) else [[1-p,c] for p,c in reversed(scale)]
 transform=lambda v:np.log1p(np.maximum(np.asarray(v,dtype=float),0)) if mode=='Logarithmic' else np.asarray(v,dtype=float)
 maxv=max(zmin+.001,zmax if zmax>0 else float(d.Shortfall.max()))
 d['Colour value']=transform(d.Shortfall)
 fig=px.treemap(d,path=[px.Constant('IIC')]+path,values='Area',color='Colour value',color_continuous_scale=scale,range_color=[float(transform([zmin])[0]),float(transform([maxv])[0])],custom_data=['Shortfall','RMT_OE','WELL_CAPACITY','AGREED_TARGET'])
 fig.update_traces(textinfo='label',textfont={'size':size},marker={'line':{'width':1.5,'color':'white'}},hovertemplate='<b>%{label}</b><br>Gap: %{customdata[0]:,.1f}<br>RMT+OE: %{customdata[1]:,.1f}<br>Well capacity: %{customdata[2]:,.1f}<br>Agreed: %{customdata[3]:,.1f}<extra></extra>')
 ticks=np.linspace(zmin,maxv,6)
 fig.update_layout(template='plotly_white',height=950,font={'family':font,'size':size},margin=dict(t=30,l=5,r=5,b=5),coloraxis_colorbar=dict(title=metric,tickvals=transform(ticks).tolist(),ticktext=[f'{v:,.1f}' for v in ticks],len=.75,thickness=22))
 return fig,d
with st.sidebar:
 st.header('📁 IIC workbook');uploaded=st.file_uploader('Upload one full IIC (.xlsx)',type=['xlsx'])
 st.divider();st.subheader('🎨 Appearance');font=st.selectbox('Font',['Arial','Verdana','Tahoma','Georgia','Trebuchet MS']);size=st.slider('Chart font size',10,20,13);palette=st.selectbox('Chart palette',list(PALETTES))
if uploaded is None:st.info('Upload a full IIC workbook to begin.');st.stop()
try:wells,caps=load_iic(uploaded.getvalue())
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
for col,(name,val) in zip(st.columns(5),[('RMT + OE',t['RMT_OE']),('Well capacity',t['WELL_CAPACITY']),('Agreed target',t['AGREED_TARGET']),('After manifold',t['MF_RATE']),('Final IIC',t['IIC'])]):col.metric(name,f'{val:,.1f} mbd')
tab1,tab2,tab3,tab4,tab5,tab6=st.tabs(['📋 Capacity Gap TABLE','🧱 Flying Bricks','📊 Bottleneck Explorer','🔎 Well Explorer','🔥 Gap Heatmap','🟩 Well Treemap'])
with tab1:
 label=st.text_input('Gap analysis date',value='2027-12-31');html=html_gap(g,label,font,size)
 components.html(html,height=min(1100,180+len(g)*38),scrolling=True)
 st.download_button('⬇ Download HTML Gap Table',html,file_name='IIC_Gap_Table.html',mime='text/html')
 st.download_button('⬇ Download formatted Gap TABLE (Excel)',export_excel(g,d,caps),file_name='IIC_Capacity_Gap_TABLE.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
with tab2:
 level=st.radio('Flying Bricks for',['All IIC','CPS','Manifold','Reservoir'],horizontal=True)
 alloc=allocated_well_delivery(d,g)
 if level=='All IIC':sub=alloc;title='All IIC'
 elif level=='CPS':choice=st.selectbox('Choose CPS',sorted(alloc.System.unique()));sub=alloc[alloc.System==choice];title=choice
 elif level=='Manifold':
  choices=sorted((alloc.System+' / '+alloc['Facility Manifold']).unique());choice=st.selectbox('Choose manifold',choices);sub=alloc[(alloc.System+' / '+alloc['Facility Manifold'])==choice];title=choice
 else:choice=st.selectbox('Choose reservoir',sorted(alloc.Reservoir.unique()));sub=alloc[alloc.Reservoir==choice];title=choice
 stages=stages_for(sub)
 st.plotly_chart(waterfall(stages,'Flying Bricks | '+title,font,size,palette),use_container_width=True)
 st.info(f'Well capacity: {sub.WELL_CAPACITY.sum():,.1f} mbd | RMT+OE: {stages[0]:,.1f} | Agreed: {stages[1]:,.1f} | Manifold: {stages[2]:,.1f} | Final IIC: {stages[-1]:,.1f}')
 if level!='All IIC':st.caption('Shared manifold/CPS delivery allocated proportionally by agreed target. Diagnostic allocation, not a separately approved IIC.')
 fig=go.Figure(go.Bar(x=['RMT + OE','Well capacity','Agreed target','MF constrained','CPS constrained','Final IIC'],y=[stages[0],sub.WELL_CAPACITY.sum(),stages[1],stages[2],stages[3],stages[4]],texttemplate='%{y:,.1f}',textposition='outside'))
 fig.update_layout(template='plotly_white',height=420,font={'family':font,'size':size},yaxis_title='mbd');st.plotly_chart(fig,use_container_width=True)
with tab3:
 basis=st.radio('Constraint benchmark',['RMT + OE','Agreed target'],horizontal=True);mc='MF_GAP_RMT' if basis=='RMT + OE' else 'MF_GAP_AGREED';cc='CPS_GAP_RMT' if basis=='RMT + OE' else 'CPS_GAP_AGREED'
 mf=g[['CPS','Manifold',mc]].copy();mf['Shortfall']=-mf[mc];mf['Group']=mf.CPS+' / '+mf.Manifold
 st.plotly_chart(px.bar(mf,x='Group',y='Shortfall',color='CPS',title='Manifold capacity shortfall',template='plotly_white'),use_container_width=True)
 cp=g.drop_duplicates('CPS')[['CPS',cc]].copy();cp['Shortfall']=-cp[cc]
 st.plotly_chart(px.bar(cp,x='CPS',y='Shortfall',title='CPS capacity shortfall',template='plotly_white'),use_container_width=True)
 st.dataframe(mf[mf.Shortfall>0].sort_values('Shortfall',ascending=False)[['CPS','Manifold','Shortfall']],hide_index=True,use_container_width=True)
with tab4:
 d['Well Gap']=np.minimum(0,d.WELL_CAPACITY-d.RMT_OE);well=st.selectbox('Choose well',sorted(d.Well.unique()))
 st.dataframe(d[d.Well==well],hide_index=True,use_container_width=True)
 st.dataframe(d.sort_values('Well Gap').head(30)[['Well','Reservoir','System','Facility Manifold','RMT_OE','WELL_CAPACITY','AGREED_TARGET','Well Gap']],hide_index=True,use_container_width=True)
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
 fig,treedata=colored_treemap(tree,hierarchy,metric,area,font,size,scheme,zmin,zmax,mode,reverse)
 st.plotly_chart(fig,use_container_width=True)
 st.caption('Continuous colour legend shows gap magnitude. Darker red represents larger gaps with red-ending palettes. Block area is the selected injection rate. Fixed legend limits support comparisons.')
 st.download_button('⬇ Download treemap data',treedata.to_csv(index=False),file_name='IIC_reservoir_treemap.csv',mime='text/csv')
with st.expander('Calculation definitions'):
 st.markdown('''- Well constraint = min(0, Well Capacity − RMT+OE), calculated per well.
- Manifold injection = min(sum agreed target, manifold capacity). CPS injection = min(sum manifold injection, CPS capacity).
- Missing facility limits are treated as unbounded and flagged.
- CPS constraints are counted once per CPS. PWRI is treated separately.
- Reservoir and manifold Flying Bricks allocate shared facility capacity proportionally. These are diagnostic allocations, not approved reservoir IICs.
- Treemap area is selected rate, colour is well gap magnitude; legend units are mbd or percent depending on selected metric.
''')
