const $=id=>document.getElementById(id);
const state={four:[],five:[],bad:[],map:null,markers:[],mapTypes:new Set(["rsrp","rsrq","both"])};
const norm=s=>String(s??"").normalize("NFKC").replace(/[\u200B-\u200D\uFEFF]/g,"").toLowerCase().replace(/[^a-z0-9]/g,"");
const aliases={time:["Measurement time","Measurement Time","Date and Time"],object:["Measurement Object Type"],measurementObject:["Measurement Object"],lat:["Latitude","Lat","GPS Latitude"],lon:["Longitude","Long","Lon","GPS Longitude"],ne:["NE Name","eNodeB Name","gNodeB Name","NodeB Name","Site Name","Network Element Name","NE"],cell:["Cell Name","Cellname","Cell Name (Serving)","Serving Cell Name","Cell ID","Cell Identity","Cell"],rsrp4:["RSRP/RSCP/RSSI/Pilot Strength(dBm)","RSRP/RSCP/RSSI/Pilot Strength (dBm)","RSRP (dBm)","RSRP"],rsrq4:["RSRQ/EcNo(dB)","RSRQ/EcNo (dB)","RSRQ (dB)","RSRQ"],rsrp5:["SSB-RSRP(dBm)","SSB-RSRP (dBm)","SSB RSRP (dBm)"],rsrq5:["SSB-RSRQ(dB)","SSB-RSRQ (dB)","SSB RSRQ (dB)"]};
function pick(h,k){const hs=h.map(v=>({v,n:norm(v)}));for(const a of aliases[k]){const n=norm(a),x=hs.find(z=>z.n===n);if(x)return x.v}return null}
function num(v){if(v==null||String(v).trim()===""||/^n\/?a$/i.test(String(v).trim())||String(v).trim()==="-")return null;if(typeof v==="number")return Number.isFinite(v)?v:null;const m=String(v).replace(/,/g,"").match(/-?\d+(?:\.\d+)?/);return m?+m[0]:null}
function dt(v){if(v instanceof Date)return v;if(typeof v==="number"&&v>20000&&v<90000)return new Date((v-25569)*86400000);if(v==null||v==="")return null;const d=new Date(v);return isNaN(d)?null:d}
function parseSheet(wb){for(const sn of (wb.SheetNames||[])){const ws=wb.Sheets[sn];if(!ws||!ws["!ref"])continue;const rg=XLSX.utils.decode_range(ws["!ref"]);const cellRefs=Object.keys(ws).filter(k=>/^[A-Z]{1,3}[0-9]+$/.test(k));for(const ref of cellRefs){const p=XLSX.utils.decode_cell(ref);if(p.r<rg.s.r)rg.s.r=p.r;if(p.c<rg.s.c)rg.s.c=p.c;if(p.r>rg.e.r)rg.e.r=p.r;if(p.c>rg.e.c)rg.e.c=p.c}const maxR=Math.min(rg.e.r,500);let headerRow=-1,headers=[];for(let rr=rg.s.r;rr<=maxR;rr++){const vals=[];for(let cc=rg.s.c;cc<=rg.e.c;cc++){const cell=ws[XLSX.utils.encode_cell({r:rr,c:cc})];vals.push(cell?String(cell.w??cell.v??"").trim():"")}if(vals.some(v=>norm(v)==="measurementtime")&&vals.some(v=>norm(v)==="measurementobjecttype")){headerRow=rr;headers=vals;break}}if(headerRow<0)continue;const rows=[];for(let rr=headerRow+1;rr<=rg.e.r;rr++){const row=[];let any=false;for(let cc=rg.s.c;cc<=rg.e.c;cc++){const cell=ws[XLSX.utils.encode_cell({r:rr,c:cc})];let v=cell?cell.v:null;if(cell&&cell.t==="d"&&!(v instanceof Date))v=new Date(v);row.push(v);if(v!==null&&v!==undefined&&String(v)!=="")any=true}if(any)rows.push(row)}return {h:headers,rows,sheet:sn}}throw Error("Header tidak ditemukan. Sheet: "+(wb.SheetNames||[]).join(", ")+". Range: "+(wb.SheetNames||[]).map(n=>n+":"+(wb.Sheets[n]?.["!ref"]||"empty")).join("; "))}
function loadFile(file,tech){return new Promise((resolve,reject)=>{const fr=new FileReader();fr.onerror=()=>reject(Error("Unable to read file"));fr.onload=e=>{try{const p=parseSheet(XLSX.read(e.target.result,{type:"array",cellDates:true})),h=p.h,ix={};Object.keys(aliases).forEach(k=>ix[k]=pick(h,k));const keys=["time","object",tech==="4G"?"rsrp4":"rsrp5",tech==="4G"?"rsrq4":"rsrq5"];const missing=keys.filter(k=>!ix[k]);if(missing.length)throw Error("Missing columns: "+missing.map(k=>aliases[k][0]).join(", "));const out=[];for(const row of p.rows){const g=k=>ix[k]?row[h.indexOf(ix[k])]:null;const obj=String(g("object")??"").trim();if(!/serving\s*cell/i.test(obj))continue;const time=dt(g("time")),rsrp=num(g(tech==="4G"?"rsrp4":"rsrp5")),rsrq=num(g(tech==="4G"?"rsrq4":"rsrq5"));if(!time||(rsrp===null&&rsrq===null))continue;const mo=String(g("measurementObject")??"").trim();const moParts=mo.match(/^([^:]+):(.+?)(?:\([^)]*\))?$/);const moTail=moParts?moParts[2].trim():mo;const cellMatch=moTail.match(/(?:^|_)(L\d+_[A-Z0-9]+|5G\d+_[A-Z0-9]+(?:_XY)?)$/i);const derivedCell=cellMatch?cellMatch[1]:moTail;const derivedNE=cellMatch?moTail.slice(0,-(cellMatch[1].length+1)):(moParts?moParts[1].trim():"Unknown NE");const cell=String(g("cell")??"").trim()||derivedCell||obj;const ne=String(g("ne")??"").trim()||derivedNE;out.push({tech,time,rsrp,rsrq,lat:num(g("lat")),lon:num(g("lon")),object:obj,measurementObject:mo,ne,cell,source:file.name})}resolve({rows:out,sheet:p.sheet,headers:h,hasNE:!!ix.ne,hasCell:!!ix.cell,derivedNE:out.some(r=>r.ne!=="Unknown NE"),derivedCell:out.some(r=>r.cell!==r.object)})}catch(err){reject(err)}};fr.readAsArrayBuffer(file)})}
function stamp(d){return d.toLocaleString()}
function day(r){return [r.time.getFullYear(),String(r.time.getMonth()+1).padStart(2,"0"),String(r.time.getDate()).padStart(2,"0")].join("-")}
function clock(r){return [String(r.time.getHours()).padStart(2,"0"),String(r.time.getMinutes()).padStart(2,"0")].join(":")}
function bad(r){return (r.rsrp!==null&&r.rsrp< -105)||(r.rsrq!==null&&r.rsrq< -16)}
function issue(r){return [(r.rsrp!==null&&r.rsrp< -105)?"Bad RSRP":"",(r.rsrq!==null&&r.rsrq< -16)?"Bad RSRQ":""].filter(Boolean).join(" + ")}
function esc(s){return String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}
function chosen(id){return [...$(id).selectedOptions].map(o=>o.value)}
function fillSelect(id,values,label){const el=$(id),old=chosen(id),vals=[...new Set(values)].filter(Boolean).sort((a,b)=>a.localeCompare(b,undefined,{numeric:true}));el.innerHTML=vals.map(v=>"<option value=\""+esc(v)+"\">"+esc(v)+"</option>").join("");[...el.options].forEach(o=>o.selected=old.includes(o.value)&&vals.includes(o.value));el.title=label+" — "+vals.length+" available"}
const filterDefs=[{id:"dateFilter",key:"date",get:day,label:"Date"},{id:"timeFilter",key:"time",get:clock,label:"Time"},{id:"neFilter",key:"ne",get:r=>r.ne,label:"NE"},{id:"cellFilter",key:"cell",get:r=>r.cell,label:"Cell Name"}];
function baseFilterRows(){const tech=$("techFilter").value;return [...(tech==="5G"?[]:state.four),...(tech==="4G"?[]:state.five)]}
function refreshFilterOptions(changedId=null){
 let candidates=baseFilterRows();
 const defs=changedId?[
  ...filterDefs.filter(d=>d.id===changedId),
  ...filterDefs.filter(d=>d.id!==changedId)
 ]:filterDefs;
 for(const def of defs){
  const values=[...new Set(candidates.map(def.get))].filter(v=>v!==null&&v!==undefined&&String(v)!=="");
  fillSelect(def.id,values,def.label);
  const selected=chosen(def.id);
  if(selected.length){
   const valid=selected.filter(v=>values.includes(v));
   if(valid.length!==selected.length){
    [...$(def.id).options].forEach(o=>o.selected=valid.includes(o.value));
   }
   const keep=new Set(valid);
   if(valid.length)candidates=candidates.filter(r=>keep.has(String(def.get(r))));
  }
 }
}
function filteredRows(){const dates=chosen("dateFilter"),times=chosen("timeFilter"),nes=chosen("neFilter"),cells=chosen("cellFilter"),tech=$("techFilter").value;return [...(tech==="5G"?[]:state.four),...(tech==="4G"?[]:state.five)].filter(r=>(!dates.length||dates.includes(day(r)))&&(!times.length||times.includes(clock(r)))&&(!nes.length||nes.includes(r.ne))&&(!cells.length||cells.includes(r.cell)))}
function chart(id,rows,m,title){
 const valid=rows.filter(r=>r[m]!==null&&r[m]!==undefined);
 const stamp=r=>r.time.getFullYear()+"-"+String(r.time.getMonth()+1).padStart(2,"0")+"-"+String(r.time.getDate()).padStart(2,"0")+" "+String(r.time.getHours()).padStart(2,"0")+":"+String(r.time.getMinutes()).padStart(2,"0")+":"+String(r.time.getSeconds()).padStart(2,"0");
 const categories=[...new Set(valid.map(stamp))].sort();
 // A serving-cell identity change ends the current line segment.
 const ordered=valid.map((r,i)=>({r,i})).sort((a,b)=>a.r.time-b.r.time||a.i-b.i);
 const segments=[];let current=null;
 for(const item of ordered){
  const r=item.r,key=JSON.stringify([r.tech,r.ne,r.cell]);
  if(!current||current.key!==key){current={key,identity:r.tech+" | NE: "+(r.ne||"Unknown NE")+" | Cell Name: "+(r.cell||"Unknown Cell"),rows:[]};segments.push(current)}
  current.rows.push(r);
 }
 const palette=["#636EFA","#EF553B","#00CC96","#AB63FA","#FFA15A","#19D3F3","#FF6692","#B6E880","#FF97FF","#FECB52","#1F77B4","#D62728"];
 const identityColors=new Map(),legendItems=[];
 const traces=segments.map(seg=>{
  if(!identityColors.has(seg.key)){identityColors.set(seg.key,palette[identityColors.size%palette.length]);legendItems.push({key:seg.key,name:seg.identity,ne:seg.rows[0].ne||"Unknown NE",cell:seg.rows[0].cell||"Unknown Cell",color:identityColors.get(seg.key)})}
  const color=identityColors.get(seg.key),rs=seg.rows;
  return {x:rs.map(stamp),y:rs.map(r=>r[m]),type:"scatter",mode:"lines+markers",name:seg.identity,legendgroup:seg.key,showlegend:false,marker:{size:4,color},line:{width:1.35,color},connectgaps:false,customdata:rs.map(r=>[r.ne,r.cell,r.tech,stamp(r)]),hovertemplate:"%{x}<br>"+m.toUpperCase()+": %{y:.1f}<br>Technology: %{customdata[2]}<br>NE: %{customdata[0]}<br>Cell Name: %{customdata[1]}<br>Measurement Time: %{customdata[3]}<extra></extra>"};
 });
 const tickStep=Math.max(1,Math.ceil(categories.length/14)),tickvals=categories.filter((v,i)=>i%tickStep===0||i===categories.length-1),ticktext=tickvals.map(v=>{const d=new Date(v.replace(" ","T"));return String(d.getDate()).padStart(2,"0")+"/"+String(d.getMonth()+1).padStart(2,"0")+" "+String(d.getHours()).padStart(2,"0")+":"+String(d.getMinutes()).padStart(2,"0")});
 const chartNode=document.getElementById(id);if(!chartNode)return;
 chartNode.style.height="285px";
 const layout={height:285,title:{text:title,font:{size:14}},margin:{l:58,r:12,t:42,b:78},paper_bgcolor:"#fff",plot_bgcolor:"#fff",font:{size:11,color:"#59697b"},xaxis:{title:{text:"Time",standoff:10},type:"category",categoryorder:"array",categoryarray:categories,tickmode:"array",tickvals,ticktext,tickangle:-90,nticks:14,tickfont:{family:"Inter,ui-sans-serif,system-ui,sans-serif",size:11,color:"#59697b"},titlefont:{family:"Inter,ui-sans-serif,system-ui,sans-serif",size:11,color:"#59697b"},gridcolor:"#edf1f5",automargin:true},yaxis:{title:m.toUpperCase()+(m==="rsrp"?" (dBm)":" (dB)"),tickmode:"linear",tick0:0,dtick:m==="rsrp"?10:5,gridcolor:"#edf1f5",automargin:true},showlegend:false,hovermode:"closest"};
 if(!traces.length)layout.annotations=[{text:"No records match the current filters",showarrow:false,x:.5,y:.5,xref:"paper",yref:"paper"}];
 Plotly.react(id,traces,layout,{responsive:true,displaylogo:false});
 let legend=document.getElementById(id+"Legend");
 if(!legend){legend=document.createElement("div");legend.id=id+"Legend";legend.className="chart-legend";chartNode.insertAdjacentElement("afterend",legend)}
 legend.innerHTML = `<div class="chart-legend-heading">Legend — NE / Cell Name</div><div class="chart-legend-list">${legendItems.map(item => `<button type="button" class="chart-legend-item" data-key="${esc(item.key)}" aria-pressed="true" title="${esc(item.name)}"><span class="chart-legend-symbol" style="--series-color:${item.color}"><i></i></span><span class="chart-legend-label"><span><b>NE:</b> ${esc(item.ne)}</span><span><b>Cell:</b> ${esc(item.cell)}</span></span></button>`).join("")}</div>`;
 legend.querySelectorAll(".chart-legend-item").forEach(btn=>btn.addEventListener("click",()=>{
  const key=btn.dataset.key,hidden=btn.getAttribute("aria-pressed")==="false",indices=traces.map((t,i)=>t.legendgroup===key?i:-1).filter(i=>i>=0);
  btn.setAttribute("aria-pressed",hidden?"true":"false");
  Plotly.restyle(chartNode,{visible:hidden?true:"legendonly"},indices);
 }));
}
function technologyTrend(id,rows,metric,title){
 const stamp=r=>r.time.getFullYear()+"-"+String(r.time.getMonth()+1).padStart(2,"0")+"-"+String(r.time.getDate()).padStart(2,"0")+" "+String(r.time.getHours()).padStart(2,"0")+":"+String(r.time.getMinutes()).padStart(2,"0")+":"+String(r.time.getSeconds()).padStart(2,"0");
 const valid=rows.filter(r=>r[metric]!==null&&r[metric]!==undefined);
 const categories=[...new Set(valid.map(stamp))].sort();
 const techStyle={"4G":{name:"EUTRAN",color:"#1f77b4"},"5G":{name:"5G NR NSA",color:"#ff7f0e"}};
 // Match the NE/Cell Name chart's segmentation: sort all samples by time,
 // then start a new line whenever the serving cell or technology changes.
 // This prevents a line from jumping between different cells.
 const ordered=valid.map((r,i)=>({r,i})).sort((a,b)=>a.r.time-b.r.time||a.i-b.i);
 const segments=[];let current=null;
 for(const item of ordered){
  const r=item.r,key=JSON.stringify([r.tech,r.ne||"Unknown NE",r.cell||"Unknown Cell"]);
  if(!current||current.key!==key){
   current={key,tech:r.tech,rows:[]};segments.push(current);
  }
  current.rows.push(r);
 }
 const shownLegend=new Set();
 const traces=segments.map(seg=>{
  const style=techStyle[seg.tech]||techStyle["4G"];
  const showlegend=!shownLegend.has(seg.tech);shownLegend.add(seg.tech);
  const rs=seg.rows;
  return {
   type:"scatter",mode:"lines+markers",name:style.name,legendgroup:seg.tech,showlegend,
   x:rs.map(stamp),y:rs.map(r=>r[metric]),
   marker:{size:4,color:style.color},
   line:{width:1.8,color:style.color},
   connectgaps:false,
   customdata:rs.map(r=>[r.ne||"Unknown NE",r.cell||"Unknown Cell",style.name,stamp(r)]),
   hovertemplate:"%{x}<br>"+metric.toUpperCase()+": %{y:.1f}<br>Technology: %{customdata[2]}<br>NE: %{customdata[0]}<br>Cell Name: %{customdata[1]}<br>Measurement Time: %{customdata[3]}<extra></extra>"
  };
 });
 const tickStep=Math.max(1,Math.ceil(categories.length/7));
 const tickvals=categories.filter((v,i)=>i%tickStep===0||i===categories.length-1);
 const ticktext=tickvals.map(v=>v.slice(8,10)+"/"+v.slice(5,7)+" "+v.slice(11,16));
 const layout={
  title:{text:title,font:{size:14}},
  margin:{l:60,r:20,t:45,b:90},paper_bgcolor:"#fff",plot_bgcolor:"#fff",
  font:{size:11,color:"#59697b"},
  xaxis:{title:"Time",type:"category",categoryorder:"array",categoryarray:categories,tickmode:"array",tickvals,ticktext,tickangle:0,nticks:7,gridcolor:"#edf1f5"},
  yaxis:{title:metric.toUpperCase()+(metric==="rsrp"?" (dBm)":" (dB)"),gridcolor:"#edf1f5",dtick:metric==="rsrp"?10:5},
  showlegend:true,legend:{orientation:"h",y:-.32,x:0,traceorder:"normal"},hovermode:"closest"
 };
 if(!valid.length)layout.annotations=[{text:"No records match the current filters",showarrow:false,x:.5,y:.5,xref:"paper",yref:"paper"}];
 Plotly.react(id,traces,layout,{responsive:true,displaylogo:false});
}function bandTrend(id,rows,metric,title){
 const bandOf=r=>{
  // Source cell naming from Measurement Object commonly has suffix _5G7/_5G21/_5G26.
  const raw=[r.cell,r.measurementObject,r.ne,r.object].filter(Boolean).join(" ").toUpperCase();
  const s=norm(raw);
  if(/(?:^|[^0-9])5G7(?:_|[^0-9]|$)|N28|700MHZ/.test(raw)||s.includes("5g7"))return "N28 · 700 MHz";
  if(/(?:^|[^0-9])5G21(?:_|[^0-9]|$)|N1(?:_|[^0-9]|$)|2100MHZ/.test(raw)||s.includes("5g21"))return "N1 · 2100 MHz";
  if(/(?:^|[^0-9])5G26(?:_|[^0-9]|$)|N41|2500MHZ/.test(raw)||s.includes("5g26"))return "N41 · 2500 MHz";
  // Also accept 5G7/5G21/5G26 as final RAT token in parsed Cell/NE fields.
  const tokens=raw.split(/[^A-Z0-9]+/).filter(Boolean);
  if(tokens.includes("5G7"))return "N28 · 700 MHz";
  if(tokens.includes("5G21"))return "N1 · 2100 MHz";
  if(tokens.includes("5G26"))return "N41 · 2500 MHz";
  return null;
 };
 const bandMeta={"N28 · 700 MHz":{color:"#00a884",order:0},"N1 · 2100 MHz":{color:"#3978d4",order:1},"N41 · 2500 MHz":{color:"#e58b25",order:2}};
 const valid=rows.filter(r=>r.tech==="5G"&&r[metric]!==null&&r[metric]!==undefined&&bandOf(r));
 const stamp=r=>r.time.getFullYear()+"-"+String(r.time.getMonth()+1).padStart(2,"0")+"-"+String(r.time.getDate()).padStart(2,"0")+" "+String(r.time.getHours()).padStart(2,"0")+":"+String(r.time.getMinutes()).padStart(2,"0")+":"+String(r.time.getSeconds()).padStart(2,"0");
 const categories=[...new Set(valid.map(stamp))].sort();
 const ordered=valid.map((r,i)=>({r,i})).sort((a,b)=>a.r.time-b.r.time||a.i-b.i);
 const groups=new Map();
 ordered.forEach(({r})=>{const band=bandOf(r),ne=r.ne||"Unknown NE",cell=r.cell||"Unknown Cell",key=JSON.stringify([band,ne,cell]);if(!groups.has(key))groups.set(key,{key,band,ne,cell,rows:[]});groups.get(key).rows.push(r)});
 const palette=["#636EFA","#EF553B","#00CC96","#AB63FA","#FFA15A","#19D3F3","#FF6692","#B6E880","#FF97FF","#FECB52","#1F77B4","#D62728"];
 const colors=new Map(),legendItems=[];
 const traces=[...groups.values()].sort((a,b)=>bandMeta[a.band].order-bandMeta[b.band].order||a.ne.localeCompare(b.ne,undefined,{numeric:true})||a.cell.localeCompare(b.cell,undefined,{numeric:true})).map(g=>{
  if(!colors.has(g.key)){colors.set(g.key,palette[colors.size%palette.length]);legendItems.push({key:g.key,band:g.band,ne:g.ne,cell:g.cell,color:colors.get(g.key)})}
  const color=colors.get(g.key),rs=g.rows;
  return {x:rs.map(stamp),y:rs.map(r=>r[metric]),type:"scatter",mode:"lines+markers",name:g.band+" | NE: "+g.ne+" | Cell: "+g.cell,legendgroup:g.key,showlegend:false,marker:{size:4,color},line:{width:1.35,color},connectgaps:false,customdata:rs.map(r=>[g.band,g.ne,g.cell,stamp(r),r.measurementObject]),hovertemplate:"%{x}<br>"+metric.toUpperCase()+": %{y:.1f}<br>Band: %{customdata[0]}<br>NE: %{customdata[1]}<br>Cell Name: %{customdata[2]}<br>Measurement Time: %{customdata[3]}<br>Measurement Object: %{customdata[4]}<extra></extra>"};
 });
 const el=document.getElementById(id);if(!el)return;el.style.height="285px";
 const tickStep=Math.max(1,Math.ceil(categories.length/14)),tickvals=categories.filter((v,i)=>i%tickStep===0||i===categories.length-1),ticktext=tickvals.map(v=>{const d=new Date(v.replace(" ","T"));return String(d.getDate()).padStart(2,"0")+"/"+String(d.getMonth()+1).padStart(2,"0")+" "+String(d.getHours()).padStart(2,"0")+":"+String(d.getMinutes()).padStart(2,"0")});
 const layout={height:285,title:{text:title,font:{size:14}},margin:{l:58,r:12,t:42,b:78},paper_bgcolor:"#fff",plot_bgcolor:"#fff",font:{size:11,color:"#59697b"},xaxis:{title:{text:"Time",standoff:10},type:"category",categoryorder:"array",categoryarray:categories,tickmode:"array",tickvals,ticktext,tickangle:-90,nticks:14,tickfont:{family:"Inter,ui-sans-serif,system-ui,sans-serif",size:11,color:"#59697b"},titlefont:{family:"Inter,ui-sans-serif,system-ui,sans-serif",size:11,color:"#59697b"},gridcolor:"#edf1f5",automargin:true},yaxis:{title:metric.toUpperCase()+(metric==="rsrp"?" (dBm)":" (dB)"),tickmode:"linear",dtick:metric==="rsrp"?10:5,gridcolor:"#edf1f5",automargin:true},showlegend:false,hovermode:"closest"};
 if(!traces.length)layout.annotations=[{text:"No records match the current filters",showarrow:false,x:.5,y:.5,xref:"paper",yref:"paper"}];
 Plotly.react(id,traces,layout,{responsive:true,displaylogo:false});
 let legend=document.getElementById(id+"Legend");if(!legend){legend=document.createElement("div");legend.id=id+"Legend";legend.className="chart-legend";el.insertAdjacentElement("afterend",legend)}
 legend.innerHTML='<div class="chart-legend-heading">Legend — Band / NE / Cell Name</div><div class="chart-legend-list">'+legendItems.map(item=>'<button type="button" class="chart-legend-item" data-key="'+esc(item.key)+'" aria-pressed="true" title="'+esc(item.band+" | "+item.ne+" | "+item.cell)+'"><span class="chart-legend-symbol" style="--series-color:'+item.color+'"><i></i></span><span class="chart-legend-label"><span><b>Band:</b> '+esc(item.band)+'</span><span><b>NE:</b> '+esc(item.ne)+' · <b>Cell:</b> '+esc(item.cell)+'</span></span></button>').join("")+'</div>';
 legend.querySelectorAll(".chart-legend-item").forEach(btn=>btn.addEventListener("click",()=>{const key=btn.dataset.key,hidden=btn.getAttribute("aria-pressed")==="false",indices=traces.map((t,i)=>t.legendgroup===key?i:-1).filter(i=>i>=0);btn.setAttribute("aria-pressed",hidden?"true":"false");Plotly.restyle(el,{visible:hidden?true:"legendonly"},indices)}));
}
function charts(rows=filteredRows()){const m=$("metricFilter").value;document.querySelectorAll(".chart-card").forEach(e=>e.style.display=m!=="all"&&e.dataset.metric!==m?"none":"block");chart("c4rsrp",rows.filter(r=>r.tech==="4G"),"rsrp","4G EUTRAN RSRP · Cell Name");chart("c4rsrq",rows.filter(r=>r.tech==="4G"),"rsrq","4G EUTRAN RSRQ · Cell Name");chart("c5rsrp",rows.filter(r=>r.tech==="5G"),"rsrp","5G NR NSA RSRP (SSB) · Cell Name");chart("c5rsrq",rows.filter(r=>r.tech==="5G"),"rsrq","5G NR NSA RSRQ (SSB) · Cell Name");chart("cmrsrp",rows,"rsrp","4G + 5G RSRP · NE / Cell Name");chart("cmrsrq",rows,"rsrq","4G + 5G RSRQ · NE / Cell Name");technologyTrend("ctechrsrp",rows,"rsrp","Technology trend · EUTRAN vs NR NSA RSRP");technologyTrend("ctechrsrq",rows,"rsrq","Technology trend · EUTRAN vs NR NSA RSRQ");bandTrend("c5bandrsrp",rows,"rsrp","5G NR NSA RAT / Band trend · RSRP");bandTrend("c5bandrsrq",rows,"rsrq","5G NR NSA RAT / Band trend · RSRQ")}
function mapDraw(rows){if(!state.map){state.map=L.map("map").setView([-2.5,118],4);L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png",{maxZoom:19,attribution:"© OpenStreetMap"}).addTo(state.map)}state.markers.forEach(x=>x.remove());state.markers=[];const allBad=rows.filter(bad),category=r=>{const a=r.rsrp!==null&&r.rsrp< -105,b=r.rsrq!==null&&r.rsrq< -16;return a&&b?"both":a?"rsrp":b?"rsrq":null},degraded=allBad.filter(r=>state.mapTypes.has(category(r))),pts=degraded.filter(r=>Number.isFinite(r.lat)&&Number.isFinite(r.lon)&&Math.abs(r.lat)<=90&&Math.abs(r.lon)<=180);pts.forEach(r=>{const a=r.rsrp!==null&&r.rsrp< -105,b=r.rsrq!==null&&r.rsrq< -16,c=a&&b?"#8656bd":a?"#d63d43":"#e58b25";const x=L.circleMarker([r.lat,r.lon],{radius:7,color:"#fff",weight:1.5,fillColor:c,fillOpacity:.9}).bindPopup("<b>"+r.tech+"</b><br>"+esc(stamp(r.time))+"<br>NE: "+esc(r.ne)+"<br>Cell: "+esc(r.cell)+"<br>"+esc(issue(r))+"<br>RSRP: "+(r.rsrp??"N/A")+" dBm<br>RSRQ: "+(r.rsrq??"N/A")+" dB<br>"+r.lat+", "+r.lon).addTo(state.map);state.markers.push(x)});if(pts.length)state.map.fitBounds(L.latLngBounds(pts.map(r=>[r.lat,r.lon])).pad(.15),{maxZoom:15});const selected=[...state.mapTypes].map(x=>({rsrp:"Bad RSRP",rsrq:"Bad RSRQ",both:"Both"}[x])).join(", ")||"None";$("mapSummary").textContent=selected+": "+pts.length+" location point(s) plotted. "+(degraded.length-pts.length)+" selected degraded record(s) without valid coordinates.";document.querySelectorAll(".map-filter").forEach(b=>b.classList.toggle("active",b.dataset.mapType==="all"?state.mapTypes.size===3:b.dataset.mapType!=="all"&&state.mapTypes.has(b.dataset.mapType)));setTimeout(()=>state.map.invalidateSize(),100)}
function update(){const rows=filteredRows(),valid=rows.filter(r=>r.rsrp!==null||r.rsrq!==null),degraded=rows.filter(bad);$("n4").textContent=rows.filter(r=>r.tech==="4G").length.toLocaleString();$("n5").textContent=rows.filter(r=>r.tech==="5G").length.toLocaleString();$("badCount").textContent=degraded.length.toLocaleString();$("badPct").textContent=valid.length?(100*degraded.length/valid.length).toFixed(1)+"%":"—";$("file4name").textContent=state.four[0]?.source||"No file loaded";$("file5name").textContent=state.five[0]?.source||"No file loaded";$("status").textContent=rows.length?rows.length.toLocaleString()+" filtered serving-cell samples":"No records match filters";$("exportBtn").disabled=!degraded.length;$("badRows").innerHTML=degraded.length?degraded.slice(0,1000).map(r=>"<tr><td>"+r.tech+"</td><td>"+esc(stamp(r.time))+"</td><td class='issue'>"+esc(issue(r))+"</td><td>"+(r.rsrp??"—")+"</td><td>"+(r.rsrq??"—")+"</td><td>"+(r.lat??"—")+"</td><td>"+(r.lon??"—")+"</td><td>"+esc(r.ne)+" / "+esc(r.cell)+"</td></tr>").join(""):"<tr><td colspan='8' class='empty'>No degraded records found for current filters.</td></tr>";mapDraw(rows);charts(rows)}
async function upload(input,tech){const file=input.files[0];if(!file)return;$("status").textContent="Reading "+tech+" file…";try{const p=await loadFile(file,tech);if(tech==="4G")state.four=p.rows;else state.five=p.rows;refreshFilterOptions();$("fileInfo").textContent=tech+" loaded: "+p.rows.length.toLocaleString()+" Serving Cell records · worksheet: "+p.sheet+". NE "+(p.hasNE?"read from dedicated column":p.derivedNE?"extracted from Measurement Object":"not identified")+"; Cell Name "+(p.hasCell?"read from dedicated column":p.derivedCell?"extracted from Measurement Object":"not identified")+". Uploading a new file replaces the previous dataset for this technology.";update()}catch(e){$("status").textContent="Upload error";$("fileInfo").textContent="Error: "+e.message;input.value=""}}
["dateFilter","timeFilter","neFilter","cellFilter"].forEach(id=>$(id).addEventListener("change",()=>{refreshFilterOptions(id);update()}));document.querySelectorAll(".map-filter").forEach(btn=>btn.addEventListener("click",()=>{const type=btn.dataset.mapType;if(type==="all"){state.mapTypes=new Set(["rsrp","rsrq","both"])}else{if(state.mapTypes.size===3)state.mapTypes=new Set();if(state.mapTypes.has(type))state.mapTypes.delete(type);else state.mapTypes.add(type)}mapDraw(filteredRows())}));
$("file4g").addEventListener("change",e=>upload(e.target,"4G"));$("file5g").addEventListener("change",e=>upload(e.target,"5G"));$("techFilter").addEventListener("change",()=>{refreshFilterOptions();update()});$("metricFilter").addEventListener("change",charts);
$("clearFilters").addEventListener("click",()=>{["dateFilter","timeFilter","neFilter","cellFilter"].forEach(id=>[...$(id).options].forEach(o=>o.selected=false));refreshFilterOptions();update()});
$("resetBtn").addEventListener("click",()=>{state.four=[];state.five=[];$("file4g").value="";$("file5g").value="";["dateFilter","timeFilter","neFilter","cellFilter"].forEach(id=>$(id).innerHTML="");$("fileInfo").textContent="Upload either or both datasets. Files are processed locally in this browser; they are not sent to a server.";update()});
$("exportBtn").addEventListener("click",()=>{const rows=filteredRows().filter(bad),data=[["Technology","Measurement time","NE","Cell Name","Issue","RSRP (dBm)","RSRQ (dB)","Latitude","Longitude"],...rows.map(r=>[r.tech,stamp(r.time),r.ne,r.cell,issue(r),r.rsrp??"",r.rsrq??"",r.lat??"",r.lon??""])];const csv=data.map(row=>row.map(v=>'"'+String(v).replace(/"/g,'""')+'"').join(",")).join("\r\n");const a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\ufeff"+csv],{type:"text/csv;charset=utf-8"}));a.download="bad_signal_measurements.csv";a.click();URL.revokeObjectURL(a.href)});
update();