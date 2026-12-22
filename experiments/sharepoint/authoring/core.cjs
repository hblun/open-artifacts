/* Declarative authoring profile: no evaluated user code, trusted renderer only. */
function createArtefactCore() {
  'use strict';
  const MAX = 10000000, own = (o,k) => Object.prototype.hasOwnProperty.call(o,k);
  const bad = new Set(['__proto__','constructor','prototype']);
  const fail = s => { throw new Error(s); };
  const obj = (o,p) => { if(!o || typeof o!=='object' || Array.isArray(o)) fail(p+' must be an object'); return o; };
  const keys = (o,allowed,p) => { obj(o,p); for(const k of Object.keys(o)) if(!allowed.includes(k)) fail(p+': unexpected '+k); };
  const str = (v,p,max=200) => { if(typeof v!=='string'||!v.trim()||v.length>max||bad.has(v)) fail(p+' must be a non-empty string'); return v; };
  const arr = (v,p,max) => { if(!Array.isArray(v)||v.length>max) fail(p+' must be an array with at most '+max+' entries'); return v; };
  const escJson = v => JSON.stringify(v).replace(/[<>&\u2028\u2029]/g, c=>'\\u'+c.charCodeAt(0).toString(16).padStart(4,'0'));
  const scalar = v => v===null||typeof v==='string'||typeof v==='boolean'||(typeof v==='number'&&Number.isFinite(v));
  const id = (v,p) => { str(v,p,80); if(!/^[A-Za-z][A-Za-z0-9_-]*$/.test(v)) fail(p+' invalid identifier'); return v; };
  function jsonRows(rows,p) {
    arr(rows,p,100000);
    const cols = new Set();
    for(const [i,row] of rows.entries()){
      obj(row,p+' row '+(i+1));
      for(const [k,v] of Object.entries(row)){str(k,p+' column',200);cols.add(k);if(!scalar(v))fail(p+' rows must contain scalar cells');}
    }
    if(cols.size>500)fail(p+' has too many columns');
    return {rows, columns:[...cols]};
  }
  function binding(b,p){
    keys(b,['spItemUrl','fileName','sheet'],p);
    const raw=str(b.spItemUrl,p+' URL',1500);
    let u;try{u=new URL(raw);}catch{fail(p+' invalid URL');}
    if(u.protocol!=='https:'||u.username||u.password||u.port||u.search||u.hash||
      !(u.hostname==='graph.microsoft.com'||/^[a-z0-9-]+\.sharepoint\.com$/.test(u.hostname))||
      !/^\/(?:_api\/v2\.0|v1\.0)\/drives\/[A-Za-z0-9_!.-]+\/items\/[A-Za-z0-9_!.-]+$/.test(u.pathname))
      fail(p+' requires a resolved SharePoint/Graph driveItem URL, not a sharing URL');
    const name=str(b.fileName,p+' filename',255);
    if(/[\\/]/.test(name)||!(/\.(csv|xlsx)$/i.test(name))) fail(p+' requires the resolved CSV/XLSX filename');
    if(/\.xlsx$/i.test(name))str(b.sheet,p+' sheet',255);
    else if(own(b,'sheet'))fail(p+' CSV cannot have a sheet');
  }
  const required = {table:['columns'],count:[],sum:['value'],bar:['category'],timeline:['label','start','end']};
  function validate(d,target){
    keys(d,['version','title','description','sources','components'],'Document');
    if(d.version!==1)fail('Document version must be 1');
    str(d.title,'Title');
    if(own(d,'description'))str(d.description,'Description',1000);
    if(!['standalone','sharepoint'].includes(target))fail('Unknown export target');
    const sources = arr(d.sources,'Sources',32);
    if(!sources.length)fail('At least one source required');
    const map = new Map();
    for(const s of sources){
      keys(s,['id','title','kind','rows','binding'],'Source');
      id(s.id,'Source ID');str(s.title,'Source title');
      if(map.has(s.id))fail('Duplicate source ID '+s.id);
      if(target==='standalone'){
        if(s.kind!=='snapshot'||own(s,'binding'))fail('Standalone requires an explicit snapshot; no live bindings or implicit data copies');
        jsonRows(s.rows,s.title);
      }else{
        if(s.kind!=='sharepoint'||own(s,'rows'))fail('SharePoint target accepts live bindings only; remove embedded snapshot rows');
        binding(s.binding,s.title);
      }
      map.set(s.id,s);
    }
    const components=arr(d.components,'Components',40);
    if(!components.length)fail('At least one component required');
    for(const c of components){
      keys(c,['type','title','source','width','fields'],'Component');
      if(!own(required,c.type))fail('Unsupported component '+c.type);
      str(c.title,'Component title');if(!map.has(c.source))fail('Unknown component source '+c.source);
      if(own(c,'width')&&![1,2].includes(c.width))fail('Component width must be 1 or 2');
      keys(c.fields,required[c.type],c.title+' fields');
      for(const key of required[c.type]){
        if(key==='columns'){
          const a=arr(c.fields.columns,c.title+' columns',40);
          if(!a.length||new Set(a).size!==a.length)fail(c.title+' requires distinct columns');
          a.forEach(f=>str(f,c.title+' column'));
        }else str(c.fields[key],c.title+' '+key);
      }
      if(target==='standalone')checkFields(c,jsonRows(map.get(c.source).rows,c.source).columns);
    }
    return d;
  }
  function checkFields(c,columns){
    for(const name of Object.values(c.fields).flat())if(!columns.includes(name))fail('Missing mapped column: '+name);
  }
  function csv(text){
    text=text.replace(/^\uFEFF/,'');
    let rows=[],row=[],cell='',state='start';
    function field(){row.push(cell);cell='';state='start';}
    function record(){field();rows.push(row);row=[];if(rows.length>100001)fail('CSV too many rows');}
    for(let i=0;i<text.length;i++){
      const ch=text[i];
      if(state==='quote'){
        if(ch==='"'){if(text[i+1]==='"'){cell+='"';i++;}else state='closed';}else cell+=ch;
      }else if(ch===',')field();
      else if(ch==='\n'||ch==='\r'){if(ch==='\r'&&text[i+1]==='\n')i++;record();}
      else if(state==='closed')fail('Unexpected CSV character');
      else if(ch==='"'){if(state!=='start')fail('Unexpected CSV quote');state='quote';}
      else{cell+=ch;state='plain';}
    }
    if(state==='quote')fail('Unclosed CSV quote');
    if(row.length||cell.length||state!=='start')record();
    if(!rows.length)fail('Missing CSV headers');
    const columns=rows.shift();if(columns.length>500||new Set(columns).size!==columns.length)fail('Invalid CSV headers');
    columns.forEach(k=>str(k,'CSV header'));
    return {columns,rows:rows.map((r,i)=>{if(r.length!==columns.length)fail('CSV row '+(i+2)+' has inconsistent columns');return Object.fromEntries(columns.map((k,j)=>[k,r[j]]));})};
  }
  function read(s,host){
    if(s.kind==='snapshot')return jsonRows(s.rows,s.title);
    const b=s.binding;
    if(!host||!own(host,b.spItemUrl))fail('Open the exported file in SharePoint with access to this source');
    const e=host[b.spItemUrl];
    if(!e||e.error||e.errorCode)fail('Source unavailable or access denied');
    if(e.warning||e.truncated)fail('Incomplete source; report withheld');
    if(typeof e.content!=='string')fail('No source content');
    if(/\.csv$/i.test(b.fileName)&&e.format==='csv')return csv(e.content);
    if(/\.xlsx$/i.test(b.fileName)&&e.format==='xlsx-sheets'){
      const re=/<sheet name="([^"]+)">\r?\n([\s\S]*?)\r?\n<\/sheet>/g;
      const sheets=[...e.content.matchAll(re)];
      if(!sheets.length||e.content.replace(re,'').trim()||sheets.some(x=>/<\/?sheet\b/.test(x[2])))fail('Malformed workbook data');
      const found=sheets.filter(x=>x[1]===b.sheet);
      if(found.length!==1||found[0][2].trim()==='(empty sheet)')fail('Configured sheet missing or empty');
      return csv(found[0][2]);
    }
    fail('Unexpected source format');
  }
  function manifest(d){
    const m=new Map();
    for(const s of d.sources){
      const {spItemUrl,fileName}=s.binding;
      if(m.has(spItemUrl)&&m.get(spItemUrl).fileName!==fileName)fail('Conflicting filenames for same drive item');
      m.set(spItemUrl,{spItemUrl,fileName});
    }
    return [...m.values()];
  }
  function numeric(v){
    if(typeof v==='string'&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(v.trim()))v=Number(v);
    if(typeof v!=='number'||!Number.isFinite(v))fail('Non-numeric or missing value; cannot calculate sum');
    return v;
  }
  function day(v){
    if(typeof v!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(v))fail('Timeline requires ISO dates (YYYY-MM-DD)');
    const n=Date.parse(v+'T00:00:00Z');if(!Number.isFinite(n)||new Date(n).toISOString().slice(0,10)!==v)fail('Invalid date');
    return n/86400000;
  }
  function model(c,data){
    checkFields(c,data.columns);const r=data.rows,f=c.fields;
    switch(c.type){
      case 'table':return {columns:f.columns,rows:r};
      case 'count':return r.length;
      case 'sum':{const n=r.reduce((a,b)=>a+numeric(b[f.value]),0);if(!Number.isFinite(n))fail('Sum overflow');return n;}
      case 'bar':{const groups=new Map();for(const x of r){const k=String(x[f.category]??'(Blank)');groups.set(k,(groups.get(k)||0)+1);}return [...groups].sort((a,b)=>b[1]-a[1]);}
      case 'timeline':return r.map(x=>{const a=day(x[f.start]),b=day(x[f.end]);if(b<a)fail('Task ends before it starts');return {label:String(x[f.label]??''),a,b,start:x[f.start],end:x[f.end]};});
      default:fail('Unknown component');
    }
  }
  const css = `*{box-sizing:border-box}body{margin:0;background:var(--colorNeutralBackground2,#f5f5f5);color:var(--colorNeutralForeground1,#242424);font:14px/1.5 var(--fontFamily,"Segoe UI",Arial,sans-serif)}main{max-width:1200px;margin:auto;padding:24px}h1{font-size:28px;line-height:1.2;margin:0 0 8px}h2{font-size:17px;margin:0 0 12px}p{margin:0 0 12px}.top{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:20px}.badge{font-weight:600;color:#505050}.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px}.card{background:var(--colorNeutralBackground1,#fff);border:1px solid #ddd;border-radius:8px;padding:18px;min-width:0}.wide{grid-column:1/-1}.number{font-size:40px;font-weight:600;letter-spacing:-.04em}.muted{color:var(--colorNeutralForeground3,#616161);font-size:12px}.error{border-left:4px solid #a4262c;padding:8px;color:#a4262c;background:#fff1f0}.scroll{overflow:auto;max-height:410px}table{width:100%;border-collapse:collapse}td,th{text-align:left;padding:8px;border-bottom:1px solid #e0e0e0;vertical-align:top}th{position:sticky;top:0;background:var(--colorNeutralBackground1,#fff)}button,input{font:inherit;padding:7px 10px;border:1px solid #9b9b9b;border-radius:4px;background:var(--colorNeutralBackground1,#fff);color:inherit}button{cursor:pointer}button:focus-visible,input:focus-visible{outline:3px solid #0078d4;outline-offset:2px}.search{width:100%;margin-bottom:8px}.bar-row,.task-row{display:grid;grid-template-columns:minmax(90px,1fr) minmax(80px,2fr) auto;gap:10px;align-items:center;margin:9px 0}.track{height:12px;background:#e8e8e8;border-radius:3px;position:relative}.fill{position:absolute;height:100%;background:var(--colorBrandBackground,#0078d4);border-radius:3px}details{margin-top:20px;color:var(--colorNeutralForeground3,#616161)}summary{cursor:pointer} @media(max-width:650px){main{padding:14px}.grid{grid-template-columns:1fr}.bar-row,.task-row{grid-template-columns:minmax(70px,1fr) minmax(65px,1fr) auto}.card{padding:12px}}`;
  function render(doc,target,host,root,tools={}){
    validate(doc,target);
    const el=(tag,t,cls)=>{const n=document.createElement(tag);if(t!==undefined)n.textContent=t;if(cls)n.className=cls;return n;};
    const add=(parent,tag,t,cls)=>{const n=el(tag,t,cls);parent.append(n);return n;};
    root.replaceChildren();
    const header=add(root,'header',undefined,'top'), intro=add(header,'div');
    add(intro,'h1',doc.title);
    if(doc.description)add(intro,'p',doc.description);
    const controls=add(header,'div');
    add(controls,'p',target==='sharepoint'?'Live · SharePoint':'Standalone · embedded snapshot','badge');
    if(target==='sharepoint'&&tools.refresh){const btn=add(controls,'button','Refresh');btn.addEventListener('click',tools.refresh);}
    const grid=add(root,'div',undefined,'grid'), detail=el('details');
    add(detail,'summary','Sources and data status');const list=add(detail,'ul');
    const data=new Map();
    for(const s of doc.sources){
      try{const x=read(s,host);data.set(s.id,x);add(list,'li',s.title+' · '+x.rows.length+' rows');}
      catch(e){data.set(s.id,e);add(list,'li',s.title+' · '+e.message,'error');}
    }
    for(const c of doc.components){
      const card=add(grid,'section',undefined,'card'+(c.width===2?' wide':''));
      add(card,'h2',c.title);
      try{
        const x=data.get(c.source);if(x instanceof Error)throw x;
        const v=model(c,x);
        if(c.type==='count'||c.type==='sum')add(card,'div',Number(v).toLocaleString('en-GB',{maximumFractionDigits:4}),'number');
        else if(c.type==='table'){
          const input=add(card,'input',undefined,'search');input.placeholder='Search rows';input.setAttribute('aria-label','Search '+c.title);
          const caption=add(card,'p',undefined,'muted'), scroll=add(card,'div',undefined,'scroll'),table=add(scroll,'table'),head=add(add(table,'thead'),'tr'),body=add(table,'tbody');
          let sort=null, ascending=true;
          const draw=()=>{const q=input.value.toLowerCase();let rows=v.rows.filter(r=>v.columns.some(k=>String(r[k]??'').toLowerCase().includes(q)));if(sort!==null)rows=[...rows].sort((a,b)=>String(a[sort]??'').localeCompare(String(b[sort]??''),'en',{numeric:true})*(ascending?1:-1));body.replaceChildren();caption.textContent='Showing '+Math.min(rows.length,250)+' of '+rows.length+' matching rows';for(const r of rows.slice(0,250)){const tr=add(body,'tr');for(const k of v.columns)add(tr,'td',String(r[k]??''));}};
          for(const k of v.columns){const th=add(head,'th'),btn=add(th,'button',k);btn.addEventListener('click',()=>{ascending=sort===k?!ascending:true;sort=k;for(const t of head.children)t.removeAttribute('aria-sort');th.setAttribute('aria-sort',ascending?'ascending':'descending');draw();});}
          input.addEventListener('input',draw);draw();
        }else if(c.type==='bar'){
          if(!v.length)add(card,'p','No rows','muted');
          const max=v[0]?.[1]||1;const scroll=add(card,'div',undefined,'scroll');
          for(const [k,n] of v.slice(0,200)){const row=add(scroll,'div',undefined,'bar-row');add(row,'span',k);const track=add(row,'div',undefined,'track');const fill=add(track,'div',undefined,'fill');fill.style.width=(100*n/max)+'%';add(row,'span',String(n));}
          if(v.length>200)add(card,'p','Showing 200 of '+v.length+' groups','muted');
        }else{
          if(!v.length)add(card,'p','No tasks','muted');
          let lo=Infinity,hi=-Infinity;for(const t of v){lo=Math.min(lo,t.a);hi=Math.max(hi,t.b);}
          const range=Math.max(1,hi-lo+1),scroll=add(card,'div',undefined,'scroll');
          for(const t of v.slice(0,250)){const row=add(scroll,'div',undefined,'task-row');add(row,'span',t.label);const track=add(row,'div',undefined,'track'),fill=add(track,'div',undefined,'fill');fill.style.left=100*(t.a-lo)/range+'%';fill.style.width=100*(t.b-t.a+1)/range+'%';add(row,'span',t.start+' – '+t.end,'muted');}
          if(v.length>250)add(card,'p','Showing 250 of '+v.length+' tasks','muted');
        }
      }catch(e){add(card,'p',e.message,'error');}
    }
    root.append(detail);
  }
  function exportHtml(doc,target){
    validate(doc,target);
    const config=escJson(doc);
    const manifests=target==='sharepoint'?'<script type="application/json" class="ka-livedata-manifest">'+escJson(manifest(doc))+'</'+'script>':'';
    // Inline only, no external connections. The target-specific viewer owns data access.
    const targetJSON=escJson(target);
    const boot=`const core=(${createArtefactCore.toString()})();const target=${targetJSON};const root=document.getElementById('artefact');try{const doc=JSON.parse(document.getElementById('artefact-config').textContent);if(target==='sharepoint'){const m=JSON.parse(document.querySelector('.ka-livedata-manifest').textContent);if(JSON.stringify(m)!==JSON.stringify(core.manifest(doc)))throw new Error('Manifest does not match configured sources');}core.render(doc,target,window.__LD_RESULTS__,root,{refresh:target==='sharepoint'?()=>parent.postMessage({type:'ka-html-viewer-refresh'},'*'):null});}catch(e){root.textContent='Cannot render artefact: '+e.message;}`;
    const html='\uFEFF<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Artefact</title><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; script-src \'unsafe-inline\'; style-src \'unsafe-inline\'; img-src data: blob:; connect-src \'none\'; object-src \'none\'; base-uri \'none\'; form-action \'none\'"><style>'+css+'</style>'+manifests+'</head><body><main id="artefact"></main><script type="application/json" id="artefact-config">'+config+'</'+'script><script>'+boot+'</'+'script></body></html>';
    if(new TextEncoder().encode(html).length>MAX)fail('Export exceeds the 10 MB size limit');
    return html;
  }
  return {validate,manifest,read,csv,model,render,exportHtml,css,escJson};
}
if(typeof module!=='undefined')module.exports=createArtefactCore;
