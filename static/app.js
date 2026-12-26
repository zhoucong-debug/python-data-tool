"use strict";
const $ = id => document.getElementById(id);
const paths = {
  shield:'M12 3 4 6v5q0 7 8 10 8-3 8-10V6z M8.5 12l2.3 2.3L16 9',
  help:'M21.5 12a9.5 9.5 0 1 1-19 0 9.5 9.5 0 1 1 19 0M9 9a3 3 0 1 1 4 2.83q-1 .4-1 2.17M12 17h.01',
  flask:'M9 3h6M10 3v7L4 19q-.8 2 2 2h12q2.8 0 2-2l-6-9V3M8 14h8',
  upload:'M4 15v4q0 1 1 1h14q1 0 1-1v-4M12 15V3m-5 5 5-5 5 5',
  download:'M4 15v4q0 1 1 1h14q1 0 1-1v-4M12 3v12m-5-5 5 5 5-5',
  folder:'M2 6q0-2 2-2h5l3 3h8q2 0 2 2v9q0 2-2 2H4q-2 0-2-2zM2 10h20',
  cloud:'M7 18H6a4.5 4.5 0 0 1-.7-8.9 7 7 0 0 1 13.6.5A4.3 4.3 0 0 1 18 18h-1M12 21V10m-4 4 4-4 4 4',
  sliders:'M3 6h4m4 0h10M3 12h11m4 0h3M3 18h4m4 0h10M11 6a2 2 0 1 1-4 0 2 2 0 1 1 4 0M18 12a2 2 0 1 1-4 0 2 2 0 1 1 4 0M11 18a2 2 0 1 1-4 0 2 2 0 1 1 4 0',
  reset:'M4 10a8 8 0 1 1 1 6M4 4v6h6',
  check:'M4 12l5 5L20 6',
  database:'M20 6a8 3.3 0 1 1-16 0 8 3.3 0 1 1 16 0M4 6v12a8 3.3 0 0 0 16 0V6M4 12a8 3.3 0 0 0 16 0',
  copy:'M15 11v8q0 2-2 2H5q-2 0-2-2v-8q0-2 2-2h8q2 0 2 2M9 6V5q0-2 2-2h8q2 0 2 2v8q0 2-2 2h-1M6.5 15h5',
  wand:'m3 18 12-12 3 3L6 21zM12 9l3 3M6 3v5M3.5 5.5h5M19 14v6m-3-3h6M19 2v3m-1.5-1.5h3',
  success:'M21 12a9 9 0 1 1-9-9q2 0 4 1M8 11.5l4 4L21 6',
  grid:'M5 3.5h14q2 0 2 2v13q0 2-2 2H5q-2 0-2-2v-13q0-2 2-2M3 9h18M3 15h18M9 9v11',
  file:'M14 2H6q-2 0-2 2v16q0 2 2 2h12q2 0 2-2V8zM14 2v6h6M8 12h8M8 16h6',
  chart:'M3 3v17h18M8 16v-5M13 16V5M18 16V8',
  expand:'M3 9V4q0-1 1-1h5m6 0h5q1 0 1 1v5m0 6v5q0 1-1 1h-5m-6 0H4q-1 0-1-1v-5',
  shrink:'M3 9h6V3m6 0v6h6M3 15h6v6m6 0v-6h6',
  search:'M17.5 10.5a7 7 0 1 1-14 0 7 7 0 1 1 14 0M16 16l5 5',
  filter:'M3 4h18l-7 8v6l-4 2v-8z',
  sort:'M7 20V4L3 8m4-4 4 4M17 4v16l-4-4m4 4 4-4',
  x:'M6 6l12 12M6 18 18 6', left:'M15 6l-6 6 6 6',right:'M9 6l6 6-6 6',
  both:'m8 9 4-4 4 4m-8 6 4 4 4-4',up:'M12 20V4m-6 6 6-6 6 6',down:'M12 4v16m-6-6 6 6 6-6'
};
function icon(name) {
  return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="'+paths[name]+'"/></svg>';
}
function doc(csv) {
  return '<svg class="doc '+(csv?'csv':'excel')+'" viewBox="0 0 34 38" aria-hidden="true"><path d="M7 1h14l10 10v22q0 4-4 4H7q-4 0-4-4V5q0-4 4-4" fill="currentColor" opacity=".12"/><path d="M21 1v7q0 3 3 3h7" fill="currentColor" opacity=".5"/><rect y="13" width="27" height="19" rx="4" fill="currentColor"/><text x="13.5" y="26" font-size="10" text-anchor="middle" fill="white" font-family="Arial" font-weight="bold">'+(csv?'CSV':'XLS')+'</text></svg>';
}
document.querySelectorAll('[data-ico]').forEach(el=>el.outerHTML=icon(el.dataset.ico));
const escapeHTML = s => String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const count = n => n.toLocaleString('zh-CN');
const ops = {contains:'包含',eq:'等于',ne:'不等于',gt:'大于',ge:'大于等于',lt:'小于',le:'小于等于',blank:'为空',present:'不为空'};
const labels = new Map([['已完成','done'],['配送中','way'],['待发货','wait'],['已取消','cancelled']]);
const state = {files:[], demo:false, token:'', columns:[], tab:'result', filters:[], sort:'', desc:false, page:1, info:null};
let timer, searchTimer, requestNum=0, importing=false, exporting=false, updating=false;
function notify(message,error=false) {
  clearTimeout(timer);
  $('toast').className=error?'error':'';
  $('toast').textContent=message;
  $('toast').hidden=false;
  timer=setTimeout(()=>$('toast').hidden=true,error?5500:2800);
}
function sync() {
  const ready=!!state.token && !importing;
  $('controls').disabled=!ready;
  $('reset').disabled=!ready;
  $('clear').disabled=!ready;
  $('import').disabled=$('drop').disabled=importing;
  $('export').disabled=!ready || updating || exporting || !state.info;
  $('export').innerHTML=icon('download')+(exporting?'正在导出…':'导出 Excel');
  const syncText=importing?'正在读取表格…':updating?'正在应用规则…':state.info?'已自动应用清洗规则':'导入后自动应用规则';
  $('sync').querySelector('span').textContent=syncText;
  $('key').disabled=!$('dedupe').checked;
  $('missing').disabled=!$('fill').checked;
  $('hint').textContent=!$('fill').checked?'保留所有空值。':{
    auto:'数值取中位数，文本填“未填写”。',zero:'数值填 0，文本填“未填写”。',drop:'删除任意一列含空值的行。'
  }[$('missing').value];
}
async function post(path,body) {
  const form=body instanceof FormData;
  const r=await fetch('/api/'+path,{method:'POST',headers:{'X-Local-Tool':'1',...(!form?{'Content-Type':'application/json'}:{})},body:form?body:JSON.stringify(body)});
  if (!r.ok) {
    const msg=await r.json().catch(()=>({}));
    const err=new Error(msg.error || '处理失败，请检查文件内容或重新启动工具。');
    err.status=r.status;
    throw err;
  }
  return r;
}
function rules() {
  return {dedupe:$('dedupe').checked,key:$('dedupe').checked?$('key').value:'',trim:$('trim').checked,
    missing:$('fill').checked?$('missing').value:'keep',search:$('search').value,filters:state.filters,
    sort:state.sort,descending:state.desc};
}
function resetRules() {
  $('dedupe').checked=$('fill').checked=$('trim').checked=true;
  $('key').value='';
  $('missing').value='auto';
}
function resetView() {
  state.filters=[]; state.sort=''; state.desc=false; state.page=1;
  $('search').value='';
}
function option(value,label) {
  return '<option value="'+escapeHTML(value)+'">'+escapeHTML(label)+'</option>';
}
function columnOptions(prefix='') {
  return state.columns.map(c=>option(c,prefix+c)).join('');
}
function renderSources(sources) {
  $('demoBadge').hidden=!state.demo;
  $('fileCount').textContent=sources.length;
  $('fileList').replaceChildren();
  sources.forEach((s,i)=>{
    const el=document.createElement('div');
    el.className='file';
    const name=escapeHTML(s.name);
    const sheet=s.sheet?'工作表「'+escapeHTML(s.sheet)+'」':'CSV';
    el.innerHTML=doc(/\.csv$/i.test(s.name))+'<div title="'+name+'　'+sheet+'"><strong>'+name+'</strong><small>'+count(s.rows)+' 行　'+(s.size/1024).toFixed(1)+' KB</small></div><button class="icon" aria-label="移除 '+name+'">'+icon('x')+'</button>';
    el.querySelector('button').onclick=()=>importFiles(state.files.filter((_,j)=>i!==j),state.demo);
    $('fileList').appendChild(el);
  });
  $('demo').hidden=sources.length>0;
  $('key').innerHTML=option('','整行完全相同')+columnOptions('按列去重 · ');
  const union=state.columns.length;
  $('warning').hidden=!sources.some(s=>s.columns.length!==union);
  $('warning').textContent='文件列名不完全一致，已按同名列合并为 '+union+' 列。缺少的列将按缺失值规则处理，请核对原始数据。';
}
function clearFiles() {
  clearTimeout(searchTimer);
  ++requestNum;
  if (state.token) post('clear',{token:state.token}).catch(()=>{});
  Object.assign(state,{files:[],token:'',columns:[],demo:false,tab:'result',info:null});
  updating=false;
  resetRules(); resetView(); renderSources([]);
  $('empty').hidden=false; $('results').hidden=$('stats').hidden=true;
  $('dataTable').replaceChildren(); $('stats').replaceChildren();
  for (const key of ['original','removed','filled','result']) $(key).textContent='—';
  setTabButtons(); sync();
}
async function importFiles(files,demo=false) {
  if (importing) return;
  if (!files.length) return clearFiles();
  if (files.some(f=>!/[.](csv|xlsx|xls)$/i.test(f.name))) return notify('请选择 XLSX、XLS 或 CSV 表格。',true);
  if (files.reduce((a,f)=>a+f.size,0)>=32*1024**2) return notify('文件总大小达到 32 MB，请分批导入。',true);
  clearTimeout(searchTimer);
  importing=true; sync();
  try {
    const body=new FormData();
    files.forEach(f=>body.append('files',f));
    const data=await (await post('import',body)).json();
    if(state.token) post('clear',{token:state.token}).catch(()=>{});
    Object.assign(state,{token:data.token,files,demo,columns:data.columns,info:null,tab:'result'});
    renderSources(data.sources); resetView(); resetRules();
    await preview();
  } catch(err){notify(err.message,true);}
  finally {importing=false;sync();}
}
async function loadDemo() {
  try {
    const files=await Promise.all(['销售订单_01.xlsx','销售订单_02.csv'].map(async(name,i)=>{
      const r=await fetch('/sample/'+i);
      if(!r.ok) throw new Error('示例文件读取失败');
      return new File([await r.blob()],name);
    }));
    if (!state.token) await importFiles(files,true);
  } catch(err){notify(err.message,true);}
}
function addFiles(list) {
  if (!list.length) return;
  const next=state.demo?[]:[...state.files];
  for(const f of list) {
    if (!next.some(old=>old.name===f.name && old.size===f.size && old.lastModified===f.lastModified)) next.push(f);
  }
  if(!state.demo && next.length===state.files.length) return notify('所选文件已在列表中。');
  importFiles(next);
}
$('drop').onclick=$('import').onclick=()=>$('files').click();
$('files').onchange=()=>{addFiles($('files').files);$('files').value='';};
window.addEventListener('dragover',e=>{e.preventDefault();$('drop').classList.add('over');});
window.addEventListener('dragleave',e=>{if(!e.relatedTarget)$('drop').classList.remove('over');});
window.addEventListener('drop',e=>{e.preventDefault();$('drop').classList.remove('over');addFiles(e.dataTransfer.files);});
$('clear').onclick=clearFiles;
$('demo').onclick=$('emptyDemo').onclick=loadDemo;
$('reset').onclick=()=>{resetRules();preview();};
$('controls').onchange=()=>preview();
$('size').onchange=()=>preview();
$('search').oninput=()=>{
  clearTimeout(searchTimer); ++requestNum; updating=true;sync();
  searchTimer=setTimeout(()=>preview(),250);
};
function setTabButtons() {
  document.querySelectorAll('[data-tab]').forEach(btn=>{
    btn.setAttribute('aria-pressed',btn.dataset.tab===state.tab);
    btn.disabled=!state.token;
  });
}
document.querySelectorAll('[data-tab]').forEach(btn=>btn.onclick=()=>{
  state.tab=btn.dataset.tab; preview();
});
function setExpanded(on) {
  document.body.classList.toggle('expanded',on);
  $('expand').innerHTML=icon(on?'shrink':'expand');
  $('expand').title=on?'收起预览':'展开预览';
  $('expand').setAttribute('aria-label',$('expand').title);
}
$('expand').onclick=()=>setExpanded(!document.body.classList.contains('expanded'));
document.addEventListener('keydown',e=>{if(e.key==='Escape' && !$('dialog').open)setExpanded(false);});

async function preview(page=1) {
  if (!state.token) return;
  clearTimeout(searchTimer);
  const num=++requestNum;
  updating=true;sync();
  try {
    const data=await (await post('preview',{token:state.token,rules:rules(),page,size:Number($('size').value),raw:state.tab==='raw'})).json();
    if(num!==requestNum)return;
    state.info=data; state.page=data.page;
    setTabButtons();
    for(const name of ['original','removed','filled','result']) $(name).textContent=count(data.metrics[name]);
    const drop=rules().missing==='drop';
    $('fillMetric').firstElementChild.textContent=drop?'删除缺失行':'填补空值';
    if(drop) $('filled').textContent=count(data.metrics.dropped);
    $('empty').hidden=true;
    $('results').hidden=state.tab==='stats';
    $('stats').hidden=state.tab!=='stats';
    if(state.tab==='stats') renderStats(data);
    else renderTable(data);
  } catch(err) {
    if (num!==requestNum) return;
    if (err.status===410) {clearFiles();notify('本批数据已释放，请重新导入。',true);}
    else {notify(err.message,true);state.info=null;}
  } finally {
    if (num===requestNum) {updating=false; sync();}
  }
}
function display(value,field) {
  if(value===null) return '空值';
  if(field.kind==='数值' && /金额|单价|价格|售价|费用|收入|成本/.test(field.name)){
    return Number(value).toLocaleString('zh-CN',{minimumFractionDigits:2,maximumFractionDigits:12});
  }
  if(/状态/.test(field.name) && labels.has(value))return '<span class="pill '+labels.get(value)+'">'+escapeHTML(value)+'</span>';
  return escapeHTML(value);
}
function renderTable(data) {
  const raw=state.tab==='raw';
  $('tools').hidden=raw; $('rawInfo').hidden=!raw;
  $('legend').hidden=!data.fields.some(f=>f.filled);
  $('filter').classList.toggle('active',state.filters.length>0);
  $('sort').classList.toggle('active',!!state.sort);
  renderChips(raw);
  const start=(data.page-1)*Number($('size').value);
  let html='<thead><tr><th>#</th>';
  data.fields.forEach((f,i)=>{
    const active=state.sort===f.name;
    const name=escapeHTML(f.name);
    const title=raw?name:'<button data-col="'+i+'" class="'+(active?'sorted':'')+'"><span>'+name+'</span>'+icon(active?(state.desc?'down':'up'):'both')+'</button>';
    html+='<th class="'+(f.kind==='数值'?'num':'')+'" title="'+name+'">'+title+'</th>';
  });
  html+='</tr></thead><tbody>';
  data.rows.forEach((row,i)=>{
    html+='<tr'+(raw&&data.duplicates[i]?' class="dup" title="重复行"':'')+'><td>'+(start+i+1)+'</td>';
    row.forEach((v,j)=>{
      const changed=!raw && data.filled[i][j];
      const f=data.fields[j];
      const cls=(f.kind==='数值'?'num ':'')+(changed?'changed':v===null?'blank':'');
      const label=changed?'已填充 · '+v:v??'空值';
      html+='<td class="'+cls+'" title="'+escapeHTML(label)+'">'+(raw?escapeHTML(v??'空值'):display(v,f))+'</td>';
    });
    html+='</tr>';
  });
  if(!data.total) html+='<tr><td class="noRows" colspan="'+(state.columns.length+1)+'"><p>没有符合条件的数据</p><button class="btn small" id="allRows">清除筛选和搜索</button></td></tr>';
  $('dataTable').innerHTML=html+'</tbody>';
  $('scroller').scrollTop=0;
  $('dataTable').querySelectorAll('[data-col]').forEach(btn=>btn.onclick=()=>{
    const col=state.columns[Number(btn.dataset.col)];
    if(state.sort!==col){state.sort=col; state.desc=false;}
    else if(!state.desc)state.desc=true;
    else state.sort='';
    preview();
  });
  if($('allRows'))$('allRows').onclick=()=>{resetView();preview();};
  $('range').textContent='共 '+count(data.total)+' 行，'+data.fields.length+' 列';
  renderPages(data);
}
function renderChips(raw) {
  const box=$('chips');
  box.replaceChildren();
  const chip=(label,remove)=>{
    const b=document.createElement('button');
    b.innerHTML='<span>'+escapeHTML(label)+'</span>'+icon('x');
    b.onclick=()=>{remove();preview();};
    box.appendChild(b);
  };
  state.filters.forEach((f,i)=>chip(f.column+' '+ops[f.op]+' '+f.value,()=>state.filters.splice(i,1)));
  if(state.sort)chip(state.sort+(state.desc?' 降序':' 升序'),()=>state.sort='');
  if($('search').value.trim())chip('搜索 “'+$('search').value+'”',()=>$('search').value='');
  if(box.children.length)box.append('导出同步应用');
  box.hidden=raw||!box.children.length;
}
function renderPages(data) {
  const box=$('pages');
  box.replaceChildren();
  const pages=Math.max(1,Math.ceil(data.total/Number($('size').value)));
  const page=data.page;
  const add=(index,text,label)=>{
    const btn=document.createElement('button');
    btn.innerHTML=text;
    btn.setAttribute('aria-label',label);
    btn.disabled=index<1||index>pages;
    if(index===page){btn.className='current';btn.setAttribute('aria-current','page');}
    btn.onclick=()=>preview(index);
    box.appendChild(btn);
  };
  add(page-1,icon('left'),'上一页');
  let last=0;
  for(const p of [...new Set([1,2,page-1,page,page+1,page===1?3:0,pages])].filter(x=>x>=1&&x<=pages).sort((a,b)=>a-b)) {
    if(p-last>1) {const gap=document.createElement('span');gap.textContent='…';box.appendChild(gap);}
    add(p,p,'第 '+p+' 页');last=p;
  }
  add(page+1,icon('right'),'下一页');
}
function renderStats(data) {
  const fields=data.fields, m=data.metrics;
  const table=(title,headers,rows)=>'<h3>'+title+'</h3><div class="scroller"><table><thead><tr>'+
    headers.map((h,i)=>'<th class="'+(i?'num':'')+'">'+h+'</th>').join('')+'</tr></thead><tbody>'+
    rows.map(row=>'<tr>'+row.map((v,i)=>'<td class="'+(i?'num':'')+'">'+escapeHTML(v)+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>';
  let html='<p>本次去重删除 '+count(m.removed)+' 行，因空值删除 '+count(m.dropped)+' 行，筛掉 '+count(m.filtered)+' 行。结果中仍有 '+count(m.empty)+' 个空值。统计仅包含当前处理结果。</p>';
  const numeric=fields.filter(f=>f.kind==='数值');
  if(numeric.length)html+=table('数值列统计',['字段','合计','平均值','中位数','最小值','最大值'],numeric.map(f=>[f.name,...['total','mean','median','min','max'].map(k=>f[k]?.toLocaleString('zh-CN',{maximumFractionDigits:2})??'—')]));
  html+=table('字段完整性',['字段','类型','非空数','空值数','不同值数','填补数'],fields.map(f=>[f.name,f.kind,count(f.count),count(f.empty),count(f.unique),count(f.filled)]));
  html+='<p>概况中的填补数按筛选前计算。编号、日期、空列和去重键保留空白。</p>';
  $('stats').innerHTML=html;
}

function modal(title,html,confirm,save) {
  $('modalTitle').textContent=title;
  $('modalContent').innerHTML=html;
  $('formError').textContent='';
  $('confirm').textContent=confirm;
  $('cancel').hidden=!save;
  $('modalForm').onsubmit=e=>{
    e.preventDefault();
    if(!save || save()!==false)$('dialog').close();
  };
  $('dialog').showModal();
}
$('close').onclick=$('cancel').onclick=()=>$('dialog').close();
$('filter').onclick=()=>{
  modal('添加筛选条件','<label>选择字段<select id="column">'+columnOptions()+'</select></label>'+
    '<label>条件<select id="op"></select></label><label id="valueLabel">筛选值<input id="value" maxlength="500" placeholder="输入筛选值"></label>'+
    '<p>多条条件需要同时满足。筛选结果将同步到统计报表和导出文件。</p>','应用筛选',()=>{
      const column=$('column').value,op=$('op').value;
      const kind=state.info.fields[$('column').selectedIndex].kind;
      const value=$('valueLabel').hidden?'':$('value').value.trim();
      let message='';
      if(!$('valueLabel').hidden) {
        if(!value)message='请输入筛选值。';
        else if(op!=='contains'&&kind==='数值'&&!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(value))message='请输入有效数字。';
        else if(op!=='contains'&&kind==='日期'&&(!/^\d{4}-\d{2}-\d{2}$/.test(value)||!Number.isFinite(Date.parse(value))||new Date(value).toISOString().slice(0,10)!==value||value<'1677-09-22'||value>'2262-04-11'))message='请按 YYYY-MM-DD 格式输入有效日期。';
      }
      if(message){$('formError').textContent=message;return false;}
      state.filters.push({column,op,value});
      preview();
    });
  const setup=()=>{
    const kind=state.info.fields[$('column').selectedIndex].kind;
    const ordered=['数值','日期'].includes(kind);
    $('op').innerHTML=Object.entries(ops).filter(([key])=>ordered||!['lt','le','gt','ge'].includes(key)).map(([k,v])=>option(k,v)).join('');
    $('op').value=ordered?'eq':'contains';
    $('valueLabel').hidden=false;
    $('value').placeholder=kind==='日期'?'YYYY-MM-DD':kind==='数值'?'请输入数字':'请输入筛选内容';
  };
  $('column').onchange=setup;
  $('op').onchange=()=>$('valueLabel').hidden=['blank','present'].includes($('op').value);
  setup();
};
$('sort').onclick=()=>{
  modal('设置排序','<label>排序字段<select id="column">'+option('','按原始顺序')+columnOptions()+'</select></label>'+
        '<label>排序方式<select id="order"><option value="asc">升序</option><option value="desc">降序</option></select></label>'+
        '<p>空值始终排在最后。也可以直接点击列标题排序。</p>','应用排序',()=>{
          state.sort=$('column').value;
          state.desc=$('order').value==='desc';
          preview();
        });
  $('column').value=state.sort;
  $('order').value=state.desc?'desc':'asc';
};
$('help').onclick=()=>modal('使用指南',
  '<p><b>1　导入本地文件</b>可多选或拖放，每批最多 30 个文件、总计小于 32 MB。首次导入会替换示例数据，后续导入会追加。每个 Excel 读取第一张工作表，首行用作列名。</p>'+
  '<p><b>2　选择清洗规则</b>按同名列合并，去掉纯空白行。依次处理首尾空格、重复行和空值。去重保留第一条，按列去重会保留空键。补值时跳过识别出的编号、日期、空列和去重键。</p>'+
  '<p><b>3　核对结果</b>原始数据中浅橙色表示空值或重复行，结果中浅绿色表示填充值。搜索、筛选、排序会影响全部结果。重置清洗规则不会清除筛选条件。</p>'+
  '<p><b>4　导出 Excel</b>下载全部处理结果、统计报表和处理记录。导出包含所有分页。源文件保持不变，本地服务关闭后内存中的数据会释放。</p>','知道了');
$('export').onclick=async()=>{
  if(!state.info||exporting)return;
  exporting=true;sync();
  try {
    const response=await post('export',{token:state.token,rules:rules()});
    const url=URL.createObjectURL(await response.blob());
    const a=document.createElement('a');
    a.href=url;
    a.download='数据处理结果_'+new Date().toISOString().replace(/\D/g,'').slice(0,14)+'.xlsx';
    document.body.appendChild(a);a.click();a.remove();
    setTimeout(()=>URL.revokeObjectURL(url),60000);
    notify('已生成 Excel，包含处理结果、统计报表和处理记录。');
  } catch(err){notify(err.message,true);}
  finally{exporting=false;sync();}
};
clearFiles();
loadDemo();
