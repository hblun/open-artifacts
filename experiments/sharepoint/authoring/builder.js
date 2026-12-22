(() => {
  'use strict';
  const core=createArtefactCore();
  const $=id=>document.getElementById(id);
  const target=$('target'),input=$('configuration'),notice=$('notice'),preview=$('preview'),save=$('download'),ack=$('consent');
  const examples=JSON.parse($('examples').textContent);
  let exportable=null;
  function reset(){
    exportable=null;save.disabled=true;ack.checked=false;preview.srcdoc='<!doctype html><p style="font:16px sans-serif;color:#555;padding:20px">Validate your configuration to preview.</p>';notice.textContent='Not validated';notice.className='notice';
    $('consent-row').hidden=target.value!=='standalone';
    $('target-help').textContent=target.value==='standalone'?'Embeds a snapshot in the file. Anyone receiving it can inspect all included rows, even hidden columns.':'Uses only explicit live SharePoint bindings. No source rows are embedded. Live data appears inside SharePoint only.';
  }
  function loadExample(){input.value=JSON.stringify(examples[target.value],null,2);reset();}
  function validate(){
    exportable=null;save.disabled=true;
    try{
      const doc=JSON.parse(input.value);
      exportable=core.exportHtml(doc,target.value);
      preview.srcdoc=exportable;
      const fake=target.value==='sharepoint'&&doc.sources.some(s=>s.binding.spItemUrl.includes('/EXAMPLE_DRIVE/')||s.binding.spItemUrl.includes('/EXAMPLE_ITEM'));
      if(fake){notice.textContent='Example IDs are placeholders. Replace them with authenticated driveItem identifiers before exporting.';exportable=null;}
      else notice.textContent=target.value==='sharepoint'?'Configuration valid. Source permissions, field mappings and viewer behaviour still need a live tenant check.':'Configuration valid. Review the preview and confirm the snapshot before exporting.';
      notice.className='notice success';save.disabled=!exportable||(target.value==='standalone'&&!ack.checked);
    }catch(e){preview.srcdoc='<!doctype html><p style="font:16px sans-serif;padding:20px">Fix configuration errors to preview.</p>';notice.textContent=e.message;notice.className='notice error';}
  }
  target.addEventListener('change',reset);
  input.addEventListener('input',reset);
  $('example').addEventListener('click',loadExample);
  $('validate').addEventListener('click',validate);
  $('file').addEventListener('change',async e=>{
    const f=e.target.files[0];if(!f)return;
    try{if(f.size>10000000)throw new Error('Configuration exceeds 10 MB');input.value=await f.text();reset();}catch(err){reset();notice.textContent=err.message;}
    e.target.value='';
  });
  ack.addEventListener('change',()=>{save.disabled=!exportable||(target.value==='standalone'&&!ack.checked);});
  save.addEventListener('click',()=>{
    if(!exportable||(target.value==='standalone'&&!ack.checked))return;
    const url=URL.createObjectURL(new Blob([exportable],{type:'text/html;charset=utf-8'})),a=document.createElement('a');
    a.href=url;a.download='artefact-'+target.value+'.html';a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);
  });
  loadExample();
})();
