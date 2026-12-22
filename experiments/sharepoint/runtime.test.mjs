import {readFileSync} from 'node:fs';
import {runInNewContext} from 'node:vm';
import assert from 'node:assert/strict';
import {test} from 'node:test';
const code=readFileSync(new URL('./runtime.js',import.meta.url),'utf8');
const url='https://example.sharepoint.com/_api/v2.0/drives/DRIVE/items/ITEM';
class Element {
  constructor(tag='div'){this.tag=tag;this.hidden=false;this.children=[];this.textContent='';this.listeners={};this.attributes={};}
  append(...nodes){this.children.push(...nodes);}
  appendChild(node){this.append(node);return node;}
  replaceChildren(...nodes){this.children=[...nodes];}
  addEventListener(type,fn){this.listeners[type]=fn;}
  querySelectorAll(){return this.drawings??[];}
  closest(){return null;}
  getAttribute(name){return this.attributes[name];}
}
function launch({content='bridge,bikes\nFirst,2\nSecond,3',live=false,host,filename='data.csv',sheet,usesD3=false,managed=false,params={}}={}){
  const nodes=Object.fromEntries(['oa-sp-config','dash-root','oa-sp-status','oa-sp-fallback','oa-sp-provenance','oa-sp-refresh'].map(x=>[x,new Element()]));
  const src=live?{title:'Counts',format:'csv',binding:{spItemUrl:url,fileName:filename,...(sheet?{sheet}:{})}}:{title:'Counts',format:'csv',content};
  nodes['oa-sp-config'].textContent=JSON.stringify({mode:live?'live':'snapshot',title:'Counts',datasets:{bikes:src},params,usesD3});
  const messages=[], queue=[];
  const context={document:{getElementById:id=>nodes[id],createElement:tag=>new Element(tag)}, structuredClone,
    location:{hash:''}, requestAnimationFrame:fn=>queue.push(fn), MutationObserver:class{observe(){}},setTimeout:()=>{},parent:{postMessage:(m,o)=>messages.push([m,o])},addEventListener:()=>{}, __LD_RESULTS__:host};
  if(managed)context.d3={};
  context.window=context;
  runInNewContext(code, context);
  const runQueue=()=>{while(queue.length)queue.shift()();};
  return {context,dash:context.dash,nodes,messages,runQueue};
}
test('CSV honors quotes, embedded newlines, CRLF, and exact header order',()=>{
  const {dash}=launch({content:'bridge,bikes\r\n"North, bank",2\r\n"South\nBank",3\r\n'});
  assert.equal(dash.data('bikes').status,'ok');
  assert.equal(dash.data('bikes').data[0].bridge,'North, bank');
  assert.equal(dash.data('bikes').data[1].bridge,'South\nBank');
  assert.equal(dash.data('bikes').columns.join(','),'bridge,bikes');
});
test('missing, denied, warned, and malformed live data fail closed',()=>{
  for(const host of [{},{[url]:{errorCode:'access-denied'}},{[url]:{warning:'cut',format:'csv',content:'a\n1'}},{[url]:{format:'csv',content:'a,b\n1,2,3'}}]){
    const {dash,context,nodes}=launch({live:true,host});
    assert.notEqual(dash.data('bikes').status,'ok');
    assert.equal(context.__oaSharePointCanRun,false);
    assert.ok(nodes['dash-root'].hidden);
    assert.match(nodes['oa-sp-status'].textContent,/No dashboard calculations/);
  }
});
test('native fallback when managed D3 absent',()=>{
  const {nodes}=launch({usesD3:true});
  assert.ok(nodes['dash-root'].hidden);
  assert.equal(nodes['oa-sp-fallback'].hidden,false);
  assert.match(nodes['oa-sp-status'].textContent,/Managed D3 is unavailable/);
  assert.equal(nodes['oa-sp-fallback'].children.at(-1).children[1].children.length,2);
});
test('CSV LiveData reads current host payload, refresh asks parent only on click',()=>{
  const host={[url]:{format:'csv',content:'bridge,bikes\nLive,99'}};
  const {dash,nodes,messages}=launch({live:true,host});
  assert.equal(dash.data('bikes').data[0].bikes,'99');
  assert.equal(messages.length,0);
  nodes['oa-sp-refresh'].listeners.click();
  assert.equal(messages[0][0].type,'ka-html-viewer-refresh');
});
test('XLSX explicit sheet, missing sheet and ambiguous envelope',()=>{
  const content='<sheet name="Other">\nbridge,bikes\nOther,999\n</sheet>\n\n<sheet name="Survey">\nbridge,bikes\nOne,21\nTwo,9\n</sheet>';
  for(const [sheet,want] of [['Survey','ok'],['Missing','error']]){
    const {dash}=launch({live:true,filename:'counts.xlsx',sheet,host:{[url]:{format:'xlsx-sheets',content}}});
    assert.equal(dash.data('bikes').status,want);
    if(want==='ok')assert.equal(dash.data('bikes').data[0].bridge,'One');
  }
});
test('read-only calc and draw, parameter updates and reset',()=>{
  const {dash,nodes,context,runQueue}=launch({params:{multiplier:1}});
  dash.calc('sum',{inputs:['bikes'],fn:rows=>rows.reduce((s,r)=>s+Number(r.bikes),0)*dash.params().multiplier});
  const node=new Element('span');node.attributes['data-draw']='total';nodes['dash-root'].drawings=[node];
  dash.draw('total',n=>n.textContent=String(dash.data('sum').data));
  context.__oaSharePointStart();assert.equal(node.textContent,'5');
  dash.setParams({multiplier:2});runQueue();assert.equal(node.textContent,'10');
  dash.resetParams();runQueue();assert.equal(node.textContent,'5');
  dash.calc('cycle',{inputs:['cycle'],fn:x=>x});
  assert.equal(dash.data('cycle').status,'error');
  dash.calc('bad',{fn:()=>Infinity});assert.equal(dash.data('bad').status,'error');
});
test('author error switches to safe fallback',()=>{
  const {nodes,context}=launch();
  context.__oaSharePointRun(()=>{throw Error('test')});
  assert.ok(nodes['dash-root'].hidden);
  assert.match(nodes['oa-sp-status'].textContent,/Unsupported author script/);
});
