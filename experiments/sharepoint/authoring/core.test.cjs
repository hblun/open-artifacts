const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs');
const core=require('./core.cjs')();
const snapshot=()=>JSON.parse(fs.readFileSync(__dirname+'/example.snapshot.json'));
const live=()=>JSON.parse(fs.readFileSync(__dirname+'/example.sharepoint.json'));
test('both profiles validate; wrong target refused',()=>{
  core.validate(snapshot(),'standalone');core.validate(live(),'sharepoint');
  assert.throws(()=>core.validate(snapshot(),'sharepoint'),/live bindings/);
  assert.throws(()=>core.validate(live(),'standalone'),/snapshot/);
});
test('snapshot metrics and arbitrary exact column mappings',()=>{
  const d=snapshot(),x=core.read(d.sources[0]);
  assert.equal(core.model(d.components[0],x),4);assert.equal(core.model(d.components[1],x),1400);
  assert.deepEqual(core.model(d.components[2],x),[['Planned',2],['Complete',1],['In progress',1]]);
  assert.equal(core.model(d.components[3],x)[3].a,core.model(d.components[3],x)[3].b);
  d.components[1].fields.value='Unknown';assert.throws(()=>core.validate(d,'standalone'),/Missing mapped column/);
});
test('strict live manifest resolution and no snapshot payload',()=>{
  const d=live(),m=core.manifest(d);
  assert.equal(m.length,1);assert.equal(m[0].fileName,'garden.xlsx');assert.equal(m[0].sheet,undefined);
  const html=core.exportHtml(d,'sharepoint');assert.ok(html.startsWith('\uFEFF'));assert.ok(html.includes('ka-livedata-manifest'));assert.ok(!html.includes('Prepare site'));
  d.sources[0].rows=[];assert.throws(()=>core.exportHtml(d,'sharepoint'),/snapshot rows/);
});
test('unresolved, credentialed and external URLs refused',()=>{
  for(const url of ['https://example.sharepoint.com/:x:/r/file','https://evil.example/_api/v2.0/drives/a/items/b','https://x:y@example.sharepoint.com/_api/v2.0/drives/a/items/b','https://example.sharepoint.com/_api/v2.0/drives/a/items/b?token=secret']){
    const d=live();d.sources[0].binding.spItemUrl=url;assert.throws(()=>core.validate(d,'sharepoint'),/resolved/);
  }
});
test('decoded workbook rows; fail closed on missing, denied, truncated or malformed',()=>{
  const s=live().sources[0], key=s.binding.spItemUrl;
  const correct={format:'xlsx-sheets',content:'<sheet name="Tasks">\nTask,Budget\n"One, two",10\n</sheet>'};
  assert.deepEqual(core.read(s,{[key]:correct}).rows,[{Task:'One, two',Budget:'10'}]);
  for(const e of [{error:'denied'},{...correct,warning:'incomplete'},{...correct,content:'wrong'},{...correct,content:correct.content.replace('Tasks','Other')}])assert.throws(()=>core.read(s,{[key]:e}));
  assert.throws(()=>core.read(s,{}));
});
test('CSV handles escaped quotes, multiline cells and refuses malformed rows',()=>{
  assert.deepEqual(core.csv('Name,Value\r\n"A ""B""\nC",0\r\n').rows,[{Name:'A "B"\nC',Value:'0'}]);
  assert.throws(()=>core.csv('x,x\n1,2'),/headers/);
  assert.throws(()=>core.csv('x,y\n1'),/inconsistent/);
  assert.throws(()=>core.csv('x\n"a'),/Unclosed/);
});
test('data stays inert in JSON and arbitrary scripts and component properties refused',()=>{
  const d=snapshot();d.title='</script><img src=x onerror=alert(1)>';const h=core.exportHtml(d,'standalone');
  assert.ok(!h.includes(d.title));assert.ok(h.includes('\\u003c/script'));
  d.components[0].script='alert(1)';assert.throws(()=>core.validate(d,'standalone'),/unexpected/);
});
test('invalid numbers and dates do not silently alter metrics',()=>{
  const d=snapshot();d.sources[0].rows[0].Budget='';const x=core.read(d.sources[0]);assert.throws(()=>core.model(d.components[1],x),/Non-numeric/);
  d.sources[0].rows[0].Start='2027-02-30';assert.throws(()=>core.model(d.components[3],x),/Invalid date/);
});
