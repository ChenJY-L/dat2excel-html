'use strict';
const $=id=>document.getElementById(id), api='/api/projects';
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const uid=()=>Array.from(crypto.getRandomValues(new Uint8Array(16)),x=>x.toString(16).padStart(2,'0')).join('');
const button=(title,cmd,cls='')=>`<button class="${cls}" data-cmd="${cmd}">${title}</button>`;
const check=(name,title,flag)=>`<label><input type="checkbox" id="${name}" ${flag?'checked':''}> ${title}</label>`;
const upload=(title,key,ext)=>`<label class="upload">${title}<input hidden type="file" accept=".${ext}" data-upload="${key}" ${ext==='dat'?'multiple':''}></label>`;
const colors=['#09786e','#da641a','#5454bb','#c63876','#2375bc','#90723c'];
let doc,p,step,preview=[],active=0,linked=true,raw=false,third=true,bg=true,limits=['',''];
let projectList=[];
const sites=['小臂内侧','小臂外侧','小臂内侧皮包骨','小臂外侧皮包骨'];
$('site-options').replaceChildren(...sites.map(site=>new Option(site,site)));
let dirty=false,saving,timer,sequence=0,previewToken=0,exporting=false;
const url=()=>api+'/'+doc.id;
const msg=e=>{$('error').hidden=!e;$('error').textContent=e?.message||e||''};
async function call(path,method='GET',body){
 const headers={'X-Data2Excel':'1'};
 if(body && !(body instanceof FormData)){headers['Content-Type']='application/json';body=JSON.stringify(body)}
 const response=await fetch(path,{method,headers,body});
 const result=await response.json();
 if(!response.ok)throw Error(result.error||'请求失败');
 return result;
}
function access(path){
 let keys=path.split('.'),key=keys.pop();
 return [keys.reduce((v,k)=>v[k],p),key];
}
function field(title,path,type='text'){
 const [obj,k]=access(path),value=obj[k]??'';
 if(type==='checkbox')return `<label><input type="checkbox" data-path="${path}" ${value?'checked':''}>${title}</label>`;
 return `<label>${title}<input type="${type}" data-path="${path}" value="${esc(value)}" ${type==='time'?'step="1"':type==='number'?'step="any"':''}></label>`;
}
function status(text,failed=false){$('state').textContent=text;$('retry').hidden=!failed}
let dismissExport;
function showProgress(percent,label,failed=false){
 clearTimeout(dismissExport);
 $('exportProgress').hidden=false;
 $('exportProgress').classList.toggle('failed',failed);
 $('exportLabel').textContent=label;
 $('exportBar').value=percent;
 $('exportPercent').textContent=percent+'%';
}
function exportButton(){
 const btn=document.querySelector('[data-cmd=export]');
 if(btn){btn.disabled=!!exporting;btn.textContent=exporting?'导出中…':'确认基准并导出'}
}
async function exportExcel(){
 if(exporting)return;
 const token=uid(),id=doc.id,base=url();
 exporting=token;
 exportButton();
 showProgress(0,'正在保存实验设置');
 let pollTimer;
 async function poll(){
  try{
   const state=await call(base+'/progress/'+token);
   if(exporting===token&&state)showProgress(state.percent,state.label);
  }catch{/* Progress is optional; the export request reports errors. */}
  if(exporting===token)pollTimer=setTimeout(poll,600);
 }
 try{
  await flush();
  if(doc?.id!==id)throw Error('已离开实验，未开始导出');
  showProgress(1,'正在读取实验文件');
  pollTimer=setTimeout(poll,350);
  const next=await call(base+'/export','POST',{revision:doc.revision,token});
  if(doc?.id===id){
   doc.files.results=next.files.results;doc.exported=next.exported;doc.stamp=next.stamp;
   downloads();
   const panel=$('downloads')?.closest('details');
   if(panel)panel.open=true;
  }
  showProgress(100,'导出完成 · '+next.files.results.length+' 份工作簿可下载');
 }catch(e){
  showProgress($('exportBar').value,'导出失败',true);
  throw e;
 }finally{
  exporting=false;
  clearTimeout(pollTimer);
  exportButton();
  dismissExport=setTimeout(()=>$('exportProgress').hidden=true,4500);
 }
}
function touch(){
 dirty=true;sequence++;clearTimeout(timer);status('等待保存');
 timer=setTimeout(()=>flush().catch(msg),550);
 if($('downloads'))downloads();
}
async function flush(){
 clearTimeout(timer);
 if(saving)await saving;
 if(!dirty)return;
 const before=sequence;
 status('正在保存…');
 const form=new FormData();
 form.set('data',JSON.stringify(p));form.set('revision',doc.revision);
 saving=call(url(),'PUT',form).then(next=>{
   doc=next;
   dirty=before!==sequence;
   status(dirty?'等待保存':'已保存');msg('');
   downloads();
 }).catch(e=>{status('保存失败',true);throw e}).finally(()=>saving=null);
 await saving;
 if(dirty)return flush();
}
async function files(key,list){
 $('view').inert=true;
 try{
   await flush();
   const form=new FormData();
   form.set('data',JSON.stringify(p));form.set('revision',doc.revision);
   if(!list)form.set('clear',key);else for(const f of list)form.append(key,f);
   status('正在核对文件…');
   doc=await call(url(),'PUT',form);p=doc.data;status('已保存');msg('');
   render();if(step===2)await refresh();
 }catch(e){if(!dirty)status('文件未更新');throw e}
 finally{$('view').inert=false}
}
async function home(){
 await flush();previewToken++;
 const docs=await call(api);
 projectList=docs;
 p=doc=null;preview=[];msg('');status('');$('actions').innerHTML=button('＋ 新建实验','new','primary');$('crumb').textContent='实验室';
 $('view').innerHTML=`<section class="center"><div class="row"><h1>实验项目</h1><span class="badge">${docs.length} 项</span><span class="grow"></span><input type="search" id="search" placeholder="搜索实验名称、受试者、测头编号或日期"></div>
 <div class="card scroll" id="list"></div></section>`;
 function list(){
  const q=$('search').value.toLowerCase();
  const items=docs.filter(x=>[x.subject,x.date,...x.groups.flat()].join(' ').toLowerCase().includes(q));
  $('list').innerHTML=items.length?`<table><thead><tr><th>实验名称</th><th>受试者</th><th>日期</th><th>测头</th><th>状态</th><th></th></tr></thead><tbody>${items.map(x=>`<tr><td>${button(esc(x.groups.map(g=>g[0]).filter(Boolean).join(' / ')||'未命名实验'),'open:'+x.id)}</td><td>${esc(x.subject)}</td><td>${esc(x.date||'—')}</td><td>${x.groups.length} 组 · ${esc(x.groups.map(g=>g[1]).join(' / '))}</td><td><span class="badge">${x.status}</span></td><td>${button('删除','delete:'+x.id,'danger')}</td></tr>`).join('')}</tbody></table>`:
  `<div class="empty"><h2>${docs.length?'没有匹配的实验':'从一组测头数据开始'}</h2><p class="muted">每组选择五环光谱和一个温度 DAT，核对分段后导出 Excel。</p>${button('＋ 新建实验','new','primary')}</div>`;
 }
 $('search').oninput=list;list();
}
async function openDoc(id){
 probeOptions(await call('/api/probes'));
 doc=id?await call(api+'/'+id):await call(api,'POST');p=doc.data;
 step=p.ready?2:id&&p.groups.length?1:0;active=0;preview=[];linked=true;raw=false;limits=['',''];
 msg('');status('已保存');render();if(step===2)await refresh();
}
const groupName=i=>p.groups[i].legend||p.groups[i].probe||'测头 '+(i+1);
function common(){
 return `<div class="grid">${field('受试者','subject')}${field('基础 TDC','tdc','number')}${field('收缩压','sbp','number')}${field('舒张压','dbp','number')}</div>
 <label>自由标注<textarea rows="5" data-path="notes" placeholder="10:00 开始测量&#10;10:05-10:15 加热&#10;备注：室温稳定">${esc(p.notes)}</textarea></label>
 <small>每行一项。时间点画虚线，时间段画虚线框；无时间的文字写入备注框。图内标注按绘图模板显示。</small>`;
}
function filename(g){return [g.date||'日期',g.name,g.probe,g.site,g.fix,p.subject].map(x=>String(x||'').replace(/[<>:"/\\|?*]/g,'_').slice(0,28)).join('-')+'.xlsx'}
function probeOptions(codes){
 $('probe-options').replaceChildren(...codes.map(code=>new Option(code,code)));
}
function probes(){
 return p.groups.map((g,i)=>`<div class="card"><div class="row"><h3>测头 ${i+1}</h3><span class="grow"></span>${button('移除','remove:'+i,'danger')}</div>
 <div class="grid">${field('实验名称',`groups.${i}.name`)}
 <label>测头编号<input id="probe${i}" list="probe-options" data-path="groups.${i}.probe" value="${esc(g.probe)}" placeholder="选择或输入编号"></label>
 <label>测量部位<input list="site-options" data-path="groups.${i}.site" value="${esc(g.site)}" placeholder="选择或输入部位"></label>
 ${field('固定方式',`groups.${i}.fix`)}
 ${field('同步性图例',`groups.${i}.legend`)}<div style="align-self:end">${button('＋ 新增编号','probe:'+i)}</div></div>
 <p class="file" id="filename${i}">${esc(filename(g))}</p>${upload(doc.files[g.id]?'替换整组 DAT':'选择本组 DAT',g.id,'dat')}
 ${g.span?`<p class="badge">${esc(g.date)} · ${esc(g.span.join(' – '))}</p><p class="file">${esc(doc.files[g.id]?.join('、'))}</p>`:'<small> 同时选择五环与温度文件</small>'}</div>`).join('')+button('＋ 添加测头','add');
}
function measurements(){
 return `<small>血糖 · 实测时间 / 数值</small>`+p.glucose.map((v,i)=>`<div class="glucose">${field('',`glucose.${i}.time`,'time')}${field('',`glucose.${i}.value`,'number')}${button('×','drop:'+i)}</div>`).join('')+button('＋ 添加血糖记录','point');
}
function options(){
 return `<div class="row">${field('OGTT','settings.ogtt','checkbox')}${field('自动分段','settings.auto','checkbox')}</div>
 <div class="grid">${field('基准周期','settings.cycle','number')}${field('间隔阈值（秒）','settings.gap','number')}</div>
 ${button('重新推荐全部基准','reset')}<p class="file">已手动设定的分段仅在重新推荐时重置。</p>
 ${upload('选择绘图模板','template','json')} ${p.template?button('恢复默认','default'):''}<p class="file">${esc(p.templateName||'内置 · 双测头模板')}</p>`;
}
function doppler(){
 return `${upload('上传共享 TXT','doppler','txt')} ${doc.files.doppler?button('移除','clear'):''}<p class="file">${esc(doc.files.doppler?.[0]||'未上传')}</p>
 ${field('手动起点（留空自动） YYYY-MM-DD HH:MM:SS','doppler.start')}
 <div class="grid">${field('偏移（秒）','doppler.offset','number')}${field('截止频率 Hz','doppler.fc','number')}</div>${field('同时导出原始插值数据','doppler.raw','checkbox')}`;
}
function downloads(){
 if(!$('downloads'))return;
 const href=url()+'/download/',names=doc.files.results||[];
 $('downloads').innerHTML=`<a href="${href}raw">原始实验数据 ZIP</a>`+(names.length?`<p class="file">${dirty||doc.exported!==doc.revision?'上次导出，未含最新修改':'已导出'} · ${esc(doc.stamp)}</p><a href="${href}results">全部工作簿 ZIP</a>`+names.map(n=>`<a href="${href}file?name=${encodeURIComponent(n)}">${esc(n)}</a>`).join(''):'');
}
function render(){
 $('crumb').textContent=step===2?`${p.date} · ${p.subject||'实验工作台'}`:'新建实验';
 $('actions').innerHTML=step===2?button('确认基准并导出','export','primary'):button('返回首页','home');
 exportButton();
 if(step<2){
 $('view').innerHTML=`<section class="center wizard"><small>步骤 ${step+1} / 2</small><h1>${step?'上传并核对各组 DAT':'填写实验公共信息'}</h1>
 ${step?probes():`<div class="card">${common()}<p class="muted">实验日期从光谱文件名识别，测量记录可稍后补充。</p></div>`}
 <div class="row"><span class="grow"></span>${step?button('上一步','back'):''}${button(step?'进入工作台 →':'下一步：测头数据 →',step?'ready':'next','primary')}</div></section>`;return;
 }
 const panel=(title,content,open='')=>`<details ${open}><summary>${title}</summary>${content}</details>`;
 $('view').innerHTML=`<div class="work" id="work"><aside>${panel('下载文件','<div id="downloads"></div>','open')}${panel('测头与文件',probes())}${panel('实验信息与标注',common())}${panel('血糖记录',`<div id="measure">${measurements()}</div>`,'open')}${panel('多普勒',doppler())}${panel('处理与模板',options())}</aside>
 <section><div class="row toolbar">${button('☰','collapse')}<h2>基准预览</h2>${check('linked','联动测头',linked)}${check('raw','扣除前',raw)}${check('third','波长差',third)}${check('bg','血糖',bg)}
 <span id="limits"><input type="number" placeholder="下限" value="${esc(limits[0])}"> – <input type="number" placeholder="上限" value="${esc(limits[1])}"></span></div>
 <div id="charts"></div><div class="card"><div class="row"><h2>基准分段</h2>${button('＋ 分段','split')}${button('刷新预览','refresh')}</div><p class="muted">实线：拖动目标基准　虚线：分段起点。按测头匹配最近周期。</p><div id="segments" class="scroll"></div></div></section></div>`;
 downloads();draw();
}
function sec(t){return t.split(':').reduce((s,x)=>s*60+Number(x),0)}
function clock(s){return new Date(((Math.round(s)%86400)+86400)%86400*1000).toISOString().slice(11,19)}
function near(t,mid){const n=sec(t);return n+Math.round((mid-n)/86400)*86400}
const rows=i=>p.groups[i].segments.length?p.groups[i].segments:preview[i]?.segments||[];
function edit(i,j,key,value){
 const targets=linked?p.groups.map((_,k)=>k):[i];
 if(linked&&targets.some(k=>rows(k).length!==rows(i).length))throw Error('各组分段数不同，请取消联动后分别调整');
 for(const k of targets){
  const next=rows(k).map(({start,target})=>({start,target}));
  if(key==='delete')next.splice(j,1);
  else if(key==='split')next.push({start:value,target:value});
  else next[j][key]=value;
  p.groups[k].segments=next;
 }
 active=i;touch();
}
async function refresh(){
 const token=++previewToken;
 await flush();
 if(token!==previewToken||step!==2)return;
 const rev=doc.revision;
 try{
  const data=await call(url()+'/preview','POST',{revision:rev});
  if(token!==previewToken||!p||step!==2)return;
  preview=data;msg('');draw();
 }catch(e){
  if(token===previewToken&&$('charts')){$('charts').textContent='预览未更新，请检查文件、分段及处理设置。';table()}
  throw e;
 }
}
function table(){
 if(!$('segments'))return;
 $('segments').innerHTML=`<table><thead><tr><th>测头</th><th>生效起点</th><th>目标基准</th><th>实际匹配</th><th>周期</th><th></th></tr></thead><tbody>`+p.groups.map((g,i)=>rows(i).map((s,j)=>{
 const matched=preview[i]?.segments[j],ok=matched?.target===s.target&&matched?.start===s.start;
 return `<tr><td>${esc(groupName(i))}</td>${['start','target'].map(k=>`<td><input type="time" step="1" data-seg="${i}:${j}:${k}" value="${esc(s[k])}" ${!j&&k==='start'?'disabled':''}></td>`).join('')}<td>${ok?matched.actual:'待匹配'}</td><td>${ok?matched.cycle:'—'}</td><td>${j?button('删除',`cut:${i}:${j}`):''}</td></tr>`;
 }).join('')).join('')+'</tbody></table>';
}
function draw(){
 if(!$('charts'))return;
 table();
 if(!preview.length||preview.length!==p.groups.length){$('charts').textContent='正在读取测头数据…';return}
 const glucose=bg?p.glucose.filter(a=>a.time&&a.value!=='').map(a=>[sec(a.time),Number(a.value)]):[];
 const start=Math.min(...preview.map(r=>r.seconds[0])),end=Math.max(...preview.map(r=>r.seconds.at(-1)));
 glucose.forEach(pt=>pt[0]=near(clock(pt[0]),(start+end)/2));glucose.sort((a,b)=>a[0]-b[0]);
 const lo=Math.min(start,glucose[0]?.[0]??start),hi=Math.max(end,glucose.at(-1)?.[0]??end,lo+1);
 const W=Math.max(560,$('charts').clientWidth-34),L=64,R=W-54,X=t=>L+(t-lo)/(hi-lo)*(R-L);
 const base=limits[0]===''?Math.min(0,...glucose.map(a=>a[1])):+limits[0];
 const top=limits[1]===''?Math.max(base+1,...glucose.map(a=>a[1])):+limits[1];
 const G=v=>148-(v-base)/(top-base||1)*132;
 const line=(x,y,a,b,stroke,extra='')=>`<line x1="${x}" y1="${y}" x2="${a}" y2="${b}" stroke="${stroke}" ${extra}/>`;
 const label=(x,y,t,color='#71828a',anchor='middle')=>`<text x="${x}" y="${y}" text-anchor="${anchor}" fill="${color}">${t}</text>`;
 let html=`<div class="row toolbar"><small>编辑测头</small><select id="active">${p.groups.map((g,i)=>`<option value="${i}" ${active===i?'selected':''}>${esc(groupName(i))}</option>`).join('')}</select>`+p.groups.map((g,i)=>`<span class="legend"><i style="background:${colors[i%colors.length]}"></i>${esc(groupName(i))}</span>`).join('')+(glucose.length?'<span class="legend"><i style="background:#bd4470"></i>血糖 · 右轴</span>':'')+'</div>';
 ['Diff35 1050','Diff35 1550','Diff35 1550-1050'].slice(0,third?3:2).forEach((title,k)=>{
 const data=preview.map(r=>r[raw?'raw':'series'][k]);
 let min=Infinity,max=-Infinity;
 for(const list of data)for(const y of list)if(y!=null){min=Math.min(min,y);max=Math.max(max,y)}
 if(!isFinite(min)){min=0;max=1}
 const pad=(max-min||.01)*.08;min-=pad;max+=pad;
 const Y=y=>148-(y-min)/(max-min)*132;
 let svg='';
 for(let j=0;j<=4;j++){
  const y=148-33*j,t=lo+j*(hi-lo)/4;
  svg+=line(L,y,R,y,'#e6edef')+label(L-6,y+4,(min+j*(max-min)/4).toPrecision(3),'#60757e','end')+label(X(t),170,clock(t));
  if(glucose.length)svg+=label(R+6,y+4,(base+(top-base)*j/4).toFixed(1),'#bd4470','start');
 }
 data.forEach((list,i)=>{
  let d='',pen='M';list.forEach((y,j)=>{
   if(y==null){pen='M';return}
   d+=pen+X(preview[i].seconds[j]).toFixed(2)+' '+Y(y).toFixed(2);pen='L';
  });
  svg+=`<path d="${d}" stroke="${colors[i%colors.length]}" stroke-width="1.8" fill="none"/>`;
 });
 if(glucose.length)svg+=`<clipPath id="clip${k}"><rect x="${L-4}" width="${R-L+8}" y="12" height="140"/></clipPath><g clip-path="url(#clip${k})"><polyline points="${glucose.map(([t,v])=>X(t)+','+G(v)).join(' ')}" fill="none" stroke="#bd4470"/>${glucose.map(([t,v])=>`<circle cx="${X(t)}" cy="${G(v)}" fill="#bd4470" r="3.5"><title>${clock(t)} · ${v}</title></circle>`).join('')}</g>`;
 rows(active).forEach((s,j)=>{
  const x=X(near(s.target,(start+end)/2)),b=X(near(s.start,(start+end)/2));
  if(j)svg+=line(b,12,b,149,'#74858f','stroke-dasharray="4 4"');
  svg+=`<g class="drag" data-index="${j}" transform="translate(${x},0)">${line(0,10,0,149,'#254554')}<path d="M-5 7H5L0 14Z" fill="#254554"/><rect x="-8" width="16" height="150" fill="transparent"/><title>${s.target}</title></g>`;
 });
 html+=`<div class="card chart"><h3>${title}</h3><svg viewBox="0 0 ${W} 180">${svg}</svg></div>`;
 });
 $('charts').innerHTML=html;
 document.querySelectorAll('.drag').forEach(node=>node.onpointerdown=e=>{
  e.preventDefault();const j=+node.dataset.index,box=node.ownerSVGElement.getBoundingClientRect();
  node.setPointerCapture(e.pointerId);
  let value;
  node.onpointermove=ev=>{
   const x=Math.max(X(start),Math.min(X(end),(ev.clientX-box.left)*W/box.width));
   value=clock(lo+(x-L)/(R-L)*(hi-lo));
   document.querySelectorAll(`.drag[data-index="${j}"]`).forEach(n=>n.setAttribute('transform',`translate(${x},0)`));
  };
  node.onpointerup=async()=>{
   node.onpointermove=null;
   if(value)try{edit(active,j,'target',value);await refresh()}catch(e){msg(e)}
  };
  node.onpointercancel=draw;
 });
}
async function command(cmd){
 const [action,arg,num]=cmd.split(':'),i=Number(arg);
 msg('');
 switch(action){
 case 'home':return home();
 case 'new':return openDoc();
 case 'open':return openDoc(arg);
 case 'probe':{
  const code=prompt('新增固定测头编号（所有实验共享）')?.trim();
  if(!code)return;
  const group=p.groups[i];
  const codes=await call('/api/probes','POST',{code});
  if(p?.groups[i]!==group)return;
  probeOptions(codes);
  group.probe=code;
  $('probe'+i).value=code;
  $('filename'+i).textContent=filename(group);
  touch();if(step===2)draw();return;
 }
 case 'delete':{
   const item=projectList.find(x=>x.id===arg);
   if(!item)return;
   const name=item.groups.map(g=>g[0]).filter(Boolean).join(' / ')||'未命名实验';
   const info=[item.date,item.subject].filter(Boolean).join(' · ');
   if(!confirm(`确定删除实验「${name}」吗？\n${info}\n原始数据、测量记录和导出文件将一并删除，此操作无法撤销。`))return;
   await call(api+'/'+arg,'DELETE',{confirmed:true,revision:item.revision});
   return home();
 }
 case 'next':step=1;if(!p.groups.length)return command('add');render();return;
 case 'back':step=0;render();return;
 case 'ready':
  if(!p.groups.length||p.groups.some(g=>!doc.files[g.id]))throw Error('请为所有测头上传 DAT');
  await flush();await call(url()+'/preview','POST',{revision:doc.revision});
  p.ready=true;step=2;touch();render();return refresh();
 case 'add':
  p.groups.push({id:uid(),name:'',probe:'',site:'',fix:'',legend:'',segments:[]});
  p.ready=false;step=1;touch();render();return;
 case 'remove':
  if(!confirm('移除该组及其原始 DAT？'))return;
  p.groups.splice(i,1);active=0;preview=[];if(!p.groups.length){step=1;p.ready=false}
  touch();render();if(step===2)await refresh();return;
 case 'point':case 'drop':
  if(action==='point')p.glucose.push({time:'',value:''});else p.glucose.splice(i,1);
  touch();$('measure').innerHTML=measurements();draw();return;
 case 'clear':return files('doppler',null);
 case 'default':delete p.template;delete p.templateName;touch();render();return;
 case 'collapse':$('work').classList.toggle('closed');draw();return;
 case 'reset':
  if(!confirm('将按当前设置重新推荐全部测头的基准，覆盖已有手动分段？'))return;
  p.groups.forEach(g=>g.segments=[]);touch();return refresh();
 case 'split':{
  const value=prompt('新分段起点（追加到最后，HH:MM:SS）');
  if(!value)return;
  if(!/^([01]\d|2[0-3]):[0-5]\d:[0-5]\d$/.test(value))throw Error('请使用 HH:MM:SS 格式');
  edit(active,0,'split',value);table();return refresh();
 }
 case 'cut':edit(i,+num,'delete');table();return refresh();
 case 'retry':await flush();if(step===2)await refresh();return;
 case 'refresh':return refresh();
 case 'export':return exportExcel();
 }
}
document.addEventListener('click',e=>{
 const btn=e.target.closest('button');
 if(btn&&!$('view').inert)command(btn.dataset.cmd||btn.id).catch(msg);
});
document.addEventListener('input',e=>{
 const t=e.target,path=t.dataset.path;
 if(!path)return;
 const [obj,key]=access(path);
 obj[key]=t.type==='checkbox'?t.checked:t.type==='number'&&t.value!==''?Number(t.value):t.type==='time'&&t.value.length===5?t.value+':00':t.value;
 touch();
 if(path.startsWith('groups.')||path==='subject')p.groups.forEach((g,i)=>{if($('filename'+i))$('filename'+i).textContent=filename(g)});
});
document.addEventListener('change',async e=>{
 const t=e.target;
 try{
  if(t.dataset.upload&&t.files.length){
   if(t.dataset.upload==='template'){
    const f=t.files[0],template=JSON.parse(await f.text());
    if(!Array.isArray(template.charts))throw Error('模板需要包含 charts 列表');
    p.template=template;p.templateName=f.name;touch();render();
   }else await files(t.dataset.upload,Array.from(t.files));
   t.value='';return;
  }
  if(t.dataset.seg){
   if(!t.value)throw Error('请填写有效时间');
   const [i,j,k]=t.dataset.seg.split(':');
   edit(+i,+j,k,t.value.length===5?t.value+':00':t.value);table();return await refresh();
  }
  if(step!==2)return;
  if(t.dataset.path?.startsWith('settings.'))return await refresh();
  if(t.id==='linked')linked=t.checked;
  if(t.id==='active')active=+t.value;
  if(t.id==='bg')bg=t.checked;
  if(t.id==='third')third=t.checked;
  if(t.id==='raw')raw=t.checked;
  if(t.parentElement.id==='limits')limits=Array.from($('limits').children,n=>n.value);
  if(!t.dataset.path||t.dataset.path.startsWith('glucose.')||t.dataset.path.startsWith('groups.'))draw();
 }catch(e){msg(e)}
});
window.addEventListener('beforeunload',e=>{if(dirty){e.preventDefault();e.returnValue=''}});
window.onresize=()=>{if(step===2&&p)draw()};
home().catch(msg);
