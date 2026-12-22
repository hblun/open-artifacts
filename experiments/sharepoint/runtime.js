/* Experimental read-only Open Artifacts Data profile for a SharePoint HTML viewer.
 * Trusted author scripts only. The viewer's opaque-origin CSP is the security boundary.
 */
(() => {
  'use strict';
  const cfg = JSON.parse(document.getElementById('oa-sp-config').textContent);
  const root = document.getElementById('dash-root');
  const status = document.getElementById('oa-sp-status');
  const fallback = document.getElementById('oa-sp-fallback');
  const provenance = document.getElementById('oa-sp-provenance');
  const validId = /^[A-Za-z][A-Za-z0-9_-]{0,79}$/;
  const badKeys = new Set(['__proto__','prototype','constructor']);
  const results = new Map(), calcs = new Map(), drawings = new Map(), callbacks = new Set();
  const defaults = structuredClone(cfg.params);
  let params = structuredClone(defaults), started = false, drawing = false, scheduled = false;
  const fail = message => { throw new Error(message); };
  const ok = (data, columns = []) => ({status:'ok',data,columns,refreshing:false,truncated:false,meta:[]});
  const problem = (message, kind='error') => ({status:kind,data:[],columns:[],message,refreshing:false,truncated:false,meta:[]});
  function csv(text) {
    text = text.replace(/^\uFEFF/,'');
    let row=[], field='', records=[], state='start';
    function emitField(){row.push(field);field='';state='start';}
    function emitRow(){emitField();records.push(row);row=[];if(records.length>100001)fail('CSV exceeds row limit');}
    for(let i=0;i<text.length;i++){
      const c=text[i];
      if(state==='quote'){
        if(c==='"'){
          if(text[i+1]==='"'){field+='"';i++;}
          else state='closed';
        } else field+=c;
      } else if(c===','){emitField();}
      else if(c==='\n'||c==='\r'){
        if(c==='\r'&&text[i+1]==='\n')i++;
        emitRow();
      } else if(state==='closed'){fail('Unexpected character after quoted CSV field');}
      else if(c==='"'){
        if(state!=='start')fail('Unexpected quote in CSV field');
        state='quote';
      } else {field+=c;state='plain';}
    }
    if(state==='quote')fail('Unclosed quoted CSV field');
    if(row.length||field.length||state!=='start')emitRow();
    if(!records.length)fail('CSV has no header');
    const columns=records.shift();
    if(columns.length>500||columns.some(h=>!h.trim()||badKeys.has(h))||new Set(columns).size!==columns.length)fail('Invalid or duplicate CSV header');
    const rows=records.map((r,i)=>{
      if(r.length!==columns.length)fail('CSV row '+(i+2)+' has a different number of cells');
      return Object.fromEntries(columns.map((h,j)=>[h,r[j]]));
    });
    return ok(rows,columns);
  }
  function jsonRows(text) {
    const v=JSON.parse(text);
    if(!Array.isArray(v)||v.length>100000||v.some(r=>!r||typeof r!=='object'||Array.isArray(r)))fail('Expected JSON array of row objects');
    const columns=[...new Set(v.flatMap(Object.keys))];
    if(columns.length>500||columns.some(k=>badKeys.has(k)||!k.trim())||v.some(r=>Object.values(r).some(c=>c!==null&&!['string','boolean','number'].includes(typeof c))))fail('Unsupported JSON row structure');
    return ok(v,columns);
  }
  function workbook(text, sheet) {
    // Decode only the documented host envelope. Ambiguous embedded envelope tags fail closed.
    const pattern=/<sheet name="([^"]+)">\r?\n([\s\S]*?)\r?\n<\/sheet>/g;
    const sheets=[...text.matchAll(pattern)];
    if(!sheets.length||text.replace(pattern,'').trim()||sheets.some(s=>/<\/?sheet\b/.test(s[2])))fail('Malformed workbook sheet envelope');
    const hit=sheets.filter(s=>s[1]===sheet);
    if(hit.length!==1)fail('Configured sheet not found or ambiguous');
    if(hit[0][2].trim()==='(empty sheet)')fail('Configured sheet is empty');
    return csv(hit[0][2]);
  }
  function read(id, spec) {
    try {
      if(cfg.mode==='snapshot')return spec.format==='csv'?csv(spec.content):jsonRows(spec.content);
      const b=spec.binding;
      const host=window.__LD_RESULTS__;
      if(!host||!Object.hasOwn(host,b.spItemUrl))return problem('Open in SharePoint with access to the bound source.','connect');
      const entry=host[b.spItemUrl];
      if(!entry||entry.error||entry.errorCode)return problem('SharePoint source unavailable'+(entry?.errorCode?' ('+String(entry.errorCode)+')':'')+'.');
      if(entry.warning||entry.truncated)return problem('Source may be incomplete. Fix the source before using this report.');
      if(typeof entry.content!=='string')return problem('SharePoint returned no decoded content.');
      if(b.fileName.toLowerCase().endsWith('.csv')&&entry.format==='csv')return csv(entry.content);
      if(b.fileName.toLowerCase().endsWith('.xlsx')&&entry.format==='xlsx-sheets')return workbook(entry.content,b.sheet);
      return problem('Unexpected source format.');
    } catch(e){return problem(String(e.message||e));}
  }
  for(const [id,spec] of Object.entries(cfg.datasets)) {
    const result=read(id,spec); results.set(id,result);
    const li=document.createElement('li');
    li.textContent=spec.title+' · '+(spec.binding?spec.binding.fileName+(spec.binding.sheet?' / '+spec.binding.sheet:''):'embedded snapshot'+(spec.updated?' ('+spec.updated+')':''))+' · '+(result.status==='ok' ? result.data.length+' rows' : result.message);
    provenance.appendChild(li);
  }
  const sourceFailures=[...results].filter(([,r])=>r.status!=='ok');
  const d3Missing=cfg.usesD3&&!window.d3;
  function showFallback(message){
    status.textContent=message;
    root.hidden=true;
    fallback.hidden=false;
    fallback.replaceChildren();
    const title=document.createElement('h1');title.textContent=cfg.title;fallback.append(title);
    for(const [id,result] of results){
      const h=document.createElement('h2');h.textContent=cfg.datasets[id].title;fallback.append(h);
      const note=document.createElement('p');
      if(result.status!=='ok'){note.textContent=result.message;fallback.append(note);continue;}
      note.textContent='Source preview: '+result.data.length+' rows'+(result.data.length>100?' (first 100 shown)':'')+'.';fallback.append(note);
      const table=document.createElement('table'),thead=document.createElement('thead'),tbody=document.createElement('tbody'),tr=document.createElement('tr');
      for(const field of result.columns){const th=document.createElement('th');th.scope='col';th.textContent=field;tr.append(th);}
      thead.append(tr);table.append(thead,tbody);
      for(const row of result.data.slice(0,100)){
        const line=document.createElement('tr');
        for(const field of result.columns){const td=document.createElement('td');td.textContent=row[field]??'';line.append(td);}
        tbody.append(line);
      }
      fallback.append(table);
    }
  }
  const invalidCalc = message => ({...problem(message),data:null});
  function data(id, active=new Set()){
    if(results.has(id))return results.get(id);
    const c=calcs.get(id);
    if(!c)return invalidCalc('Unknown data source or calculation.');
    if(active.has(id))return invalidCalc('Circular calculation.');
    try{
      const next=new Set(active);next.add(id);
      const inputs=c.inputs.map(key=>data(key,next));
      if(inputs.some(r=>r.status!=='ok'))return invalidCalc('One or more inputs unavailable.');
      const value=c.fn(...inputs.map(r=>r.data));
      if(value===undefined||(typeof value==='number'&&!Number.isFinite(value)))return invalidCalc('Calculation returned an invalid value.');
      const columns=Array.isArray(value)&&value.length&&value.every(r=>r&&typeof r==='object')?Object.keys(value[0]):[];
      return ok(value,columns);
    }catch(e){return invalidCalc('Calculation failed.');}
  }
  function runtimeFailure(message){
    window.__oaSharePointCanRun=false;showFallback(message);
  }
  function pass(name){
    if(!window.__oaSharePointCanRun||drawing)return;
    drawing=true;
    try{
      for(const node of root.querySelectorAll('[data-draw]')){
        if(node.closest('[hidden]'))continue;
        const key=node.getAttribute('data-draw');
        if(name!==undefined&&name!==key)continue;
        const fn=drawings.get(key);
        if(fn)fn(node);
      }
      if(name===undefined)for(const cb of callbacks)cb();
    }catch(e){runtimeFailure('Author script could not render; showing source data instead.');}
    finally{drawing=false;}
  }
  function schedule(){
    if(!started||scheduled||!window.__oaSharePointCanRun)return;
    scheduled=true;requestAnimationFrame(()=>{scheduled=false;pass();});
  }
  window.dash=Object.freeze({
    data,colors:['#167d75','#0078d4','#cb712d','#8561c5','#52708b'],
    calc(id,spec){
      if(!validId.test(id)||results.has(id)||calcs.has(id)||!spec||typeof spec.fn!=='function'||(spec.inputs!==undefined&&!Array.isArray(spec.inputs)))fail('Unsupported calculation declaration');
      calcs.set(id,{inputs:spec.inputs??[],fn:spec.fn});
    },
    draw(name,fn){
      if(!validId.test(name))fail('Invalid drawing id');
      if(fn===undefined){pass(name);return;}
      if(typeof fn!=='function')fail('Only function-based dash.draw is supported');
      drawings.set(name,fn);schedule();
    },
    onData(fn){if(typeof fn!=='function')fail('Invalid onData callback');callbacks.add(fn);schedule();},
    params(){return structuredClone(params);},
    setParams(next){if(!next||typeof next!=='object'||Array.isArray(next)||Object.keys(next).some(k=>badKeys.has(k)))fail('Invalid parameters');params={...params,...structuredClone(next)};schedule();},
    resetParams(){params=structuredClone(defaults);schedule();},
    setLink(id){if(validId.test(id))location.hash=id;}
  });
  window.__oaSharePointCanRun=!sourceFailures.length&&!d3Missing;
  window.__oaSharePointRun=fn=>{
    if(!window.__oaSharePointCanRun)return;
    try{fn();}catch(e){runtimeFailure('Unsupported author script; showing source data instead.');}
  };
  if(sourceFailures.length)showFallback('One or more sources could not be verified. No dashboard calculations displayed.');
  else if(d3Missing)showFallback('Managed D3 is unavailable here. Showing the underlying source tables.');
  if(cfg.mode==='live'){
    const button=document.getElementById('oa-sp-refresh');
    button.hidden=false;
    button.disabled=parent===window;
    button.addEventListener('click',()=>{
      // Only user-initiated, documented host refresh. A new iframe supplies fresh data.
      if(parent!==window){button.disabled=true;parent.postMessage({type:'ka-html-viewer-refresh'},'*');setTimeout(()=>{button.disabled=false;},5000);}
    });
  }else if(window.__oaSharePointCanRun)status.textContent='Snapshot · data does not refresh.';
  window.__oaSharePointStart=()=>{
    if(started)return;
    started=true;pass();
    if(!window.__oaSharePointCanRun)return;
    new MutationObserver(schedule).observe(root,{subtree:true,attributes:true,attributeFilter:['hidden']});
    window.addEventListener('resize',schedule);
  };
})();
