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
function field(title,path,type='text',hint=''){
 const [obj,k]=access(path),value=type==='time'?(obj[k]||'').slice(0,5):obj[k]??'';
 if(type==='checkbox')return `<label><input type="checkbox" data-path="${path}" ${value?'checked':''}>${title}</label>`;
 return `<label>${title}<input type="${type}" data-path="${path}" value="${esc(value)}" ${hint?'placeholder="'+esc(hint)+'"':''} ${type==='time'?'step="60"':type==='number'?'step="any"':''}></label>`;
}
function status(text,failed=false){$('state').textContent=text;$('retry').hidden=!failed}
let dismissExport,dismissUpload;
function showProgress(percent,label,failed=false){
 clearTimeout(dismissExport);
 transferProgress('export',percent,label,failed);
}
function transferProgress(kind,percent,label,failed=false){
 $(kind+'Progress').hidden=false;
 $(kind+'Progress').classList.toggle('failed',failed);
 $(kind+'Label').textContent=label;
 const bar=$(kind+'Bar');
 if(percent==null)bar.removeAttribute('value');else bar.value=percent;
 $(kind+'Percent').textContent=percent==null?'':percent+'%';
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
function uploadDat(form,count){
 const label='正在上传 DAT（'+count+' 个文件）';
 clearTimeout(dismissUpload);
 transferProgress('upload',0,label);
 return new Promise((resolve,reject)=>{
   const xhr=new XMLHttpRequest();
   xhr.upload.onprogress=e=>{
     const percent=e.lengthComputable&&e.total?Math.floor(100*e.loaded/e.total):null;
     transferProgress('upload',percent,label);
   };
   xhr.upload.onload=()=>transferProgress('upload',100,'DAT 已上传，正在核对文件…');
   xhr.open('PUT',url());
   xhr.setRequestHeader('X-Data2Excel','1');
   xhr.responseType='json';
   xhr.onload=()=>{
     if(xhr.status>=200&&xhr.status<300&&xhr.response)resolve(xhr.response);
     else reject(Error(xhr.response?.error||'DAT 上传失败（HTTP '+xhr.status+'）'));
   };
   xhr.onerror=()=>reject(Error('DAT 上传失败，请检查网络后重试'));
   xhr.onabort=()=>reject(Error('DAT 上传已取消'));
   xhr.send(form);
 }).then(next=>{
   transferProgress('upload',100,'DAT 已核对并保存');
   dismissUpload=setTimeout(()=>$('uploadProgress').hidden=true,2500);
   return next;
 }).catch(e=>{
   $('uploadProgress').hidden=true;
   throw e;
 });
}
async function files(key,list){
 $('view').inert=true;
 try{
   await flush();
   const form=new FormData();
   form.set('data',JSON.stringify(p));form.set('revision',doc.revision);
   if(!list)form.set('clear',key);else for(const f of list)form.append(key,f);
   const dat=list&&key!=='doppler';
   status(dat?'正在上传并核对 DAT…':'正在核对文件…');
   doc=await (dat?uploadDat(form,list.length):call(url(),'PUT',form));
   p=doc.data;status('已保存');msg('');
   previewToken++;preview=[];
   render();if(step===2)await refresh();
 }catch(e){if(!dirty)status('文件未更新');throw e}
 finally{$('view').inert=false}
}
async function home(){
 await flush();previewToken++;
 const docs=await call(api);
 lab={cloud:true};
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
 lab={cloud:true};pair='35';zoom=null;noteKey='';
 step=p.ready?2:id&&p.groups.length?1:0;active=0;preview=[];linked=true;raw=false;limits=['',''];
 msg('');status('已保存');render();if(step===2)await refresh();
}
const groupName=i=>p.groups[i].legend||p.groups[i].probe||'测头 '+(i+1);
let lab={cloud:true};
function imageControls(){
 if(!lab.cloud)return '';
 return `<div class="row">
 <label class="upload">${lab.image?'替换':'添加'}图片<input hidden id="labFile" type="file" accept="image/jpeg,image/png,image/webp"></label>
 ${lab.image?`<img src="${esc(lab.image)}" alt="实验记录预览" style="max-width:100%;max-height:160px">${button('移除图片','removeImage')}`:'<small>也可在记录框粘贴截图 · 单张 JPG / PNG / WebP ≤ 8 MB</small>'}
 </div>`;
}
function setLabImage(file){
 if(file&&(!['image/jpeg','image/png','image/webp'].includes(file.type)||file.size>8*1024*1024)){
  msg('请选择不超过 8 MB 的 JPG、PNG 或 WebP 图片');return;
 }
 const state=lab,reader=new FileReader();
 state.reader=reader;
 const finish=image=>{
  if(state!==lab||state.reader!==reader)return;
  state.reader=null;
  if(image===null)return msg('无法读取图片，请重试');
  state.image=image;
  clearDraft();
  if($('labImage'))$('labImage').innerHTML=imageControls();
 };
 if(!file)return finish('');
 reader.onload=()=>finish(reader.result);
 reader.onerror=()=>finish(null);
 reader.readAsDataURL(file);
}
async function allowDraftSkip(action){
 if(lab.reader||lab.request)throw Error('正在读取或识别实验记录，请稍候');
 if(!lab.rows?.length)return true;
 const dialog=$('draftReminder');
 $('draftWarning').textContent=action==='home'?'返回首页会丢失草稿。':'继续操作不会将草稿中的记录写入实验数据。';
 $('skipDraft').textContent={next:'暂不填入，继续下一步',export:'不填入，直接导出',home:'放弃草稿并返回首页'}[action];
 dialog.returnValue='';
 await new Promise(resolve=>{dialog.onclose=resolve;dialog.showModal()});
 if(dialog.returnValue==='skip')return true;
 $('work')?.classList.remove('closed');
 const draft=$('labDraft'),panel=draft.closest('details');
 if(panel)panel.open=true;
 draft.scrollIntoView({block:'start'});
 return false;
}
function labForm(){
 return `<label>实验记录<textarea id="labText" rows="4" maxlength="4000" placeholder="血压：120/80、125/82&#10;左前臂TDC：32、33、34&#10;09:30 血糖：5.6">${esc(lab.text)}</textarea></label>
 <div class="row">${button(lab.cloud?'生成表格':'识别并填入','recognize','primary')}${check('labCloud','使用 DeepSeek',lab.cloud)}</div>
 <div id="labImage">${imageControls()}</div>
 <small>生成或修改表格时会向 DeepSeek 发送原文、图片、当前草稿和修改要求，请先脱敏。取消勾选仅本地识别文字。修改图文或切换模式会清除草稿。</small>
 <div id="labDraft">${draftView()}</div>
 <div id="labStatus" role="status"></div>
 ${step===0?'<div id="labReview">'+labReview()+'</div>':''}`;
}
function draftView(){
 if(!lab.rows)return '';
 const rows=lab.rows.map((row,i)=>`<tr><th>${i+1}</th>${row.map(v=>`<td style="white-space:pre-wrap;overflow-wrap:anywhere">${esc(v)}</td>`).join('')}</tr>`);
 return `<h3 role="status">AI 草稿 · ${rows.length?'尚未填入，请核对后点击「确认填入」':'暂无记录'}</h3>
 <small>请核对整张表。每轮修改都会更新草稿，不会更改实验数据。</small>
 <div class="scroll"><table><thead><tr><th>#</th><th>时间</th><th>项目</th><th>内容</th></tr></thead>
 <tbody>${rows.join('')}</tbody></table></div>
 ${rows.length?'':'暂无记录，可继续补充。'}
 ${(lab.turns||[]).map((s,i)=>`<div>第 ${i+1} 轮：${esc(s)}</div>`).join('')}
 <label>修改要求<textarea id="labInstruction" rows="2" maxlength="4000" placeholder="把第 2 行时间改为 09:35，再增加 10:00 开始加热">${esc(lab.instruction)}</textarea></label>
 <div class="row">${button('发送修改','reviseLab')}${rows.length?button('确认填入','confirmLab','primary'):''}${button('放弃草稿','discardLab')}</div>`;
}
function clearDraft(){
 delete lab.rows;lab.turns=[];lab.instruction='';lab.request=null;
 if(!$('labDraft'))return;
 $('labDraft').innerHTML='';
 $('labStatus').textContent='';
 const btn=document.querySelector('[data-cmd="recognize"]');
 btn.disabled=false;btn.textContent=lab.cloud?'生成表格':'识别并填入';
}
function confirmLab(){
 const fields={},records={},notes=[],events=[];
 const names=new Map([['受试者','subject'],['体感温度','feltTemperature'],['特殊情况','specialNotes']]);
 const metrics=new Map(Object.entries(recordTypes).map(([key,[label]])=>[label,key]));
 metrics.set('腋温','coreTemperature');
 for(const [time,label,value] of lab.rows){
  const key=metrics.get(label),field=names.get(label);
  const line=[time,value].filter(Boolean).join(' ');
  if(field&&!time&&!(field in fields))fields[field]=value;
  else if(label==='活动')events.push(line);
  else if(label==='备注')notes.push(line);
  else if(key&&time){
   const parts=key==='bloodPressure'?value.split('/'): [value];
   const cols=Object.keys(recordTypes[key][1]);
   if(!/^(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(time)||parts.length!==cols.length||
      parts.some(v=>!v.trim()||!Number.isFinite(Number(v)))){
    $('labStatus').textContent='无法写入 '+time+' '+label+'，请让 AI 将时间改为 HH:MM、数值去掉单位，血压用 120/80。';
    return;
   }
   const point={time};
   cols.forEach((col,i)=>point[col]=Number(parts[i]));
   (records[key]??=[]).push(point);
  }else notes.push([time,label+'：'+value].filter(Boolean).join(' '));
 }
 const {changes,conflicts}=mergeLab({fields,records,notes,events});
 clearDraft();
 applyLab(changes,conflicts);
}
function labReview(){
 const times=new Map(),untimed=[];
 function rowsAt(time){
  const t=sec(time);
  if(!times.has(t))times.set(t,[{notes:[]}]);
  return times.get(t);
 }
 for(const key of Object.keys(recordTypes)){
  for(const point of p[key]||[]){
   if(!point.time)continue;
   const rows=rowsAt(point.time);
   let row=rows.find(r=>!r[key]);
   if(!row){row={notes:[]};rows.push(row)}
   row[key]=point;
  }
 }
 for(const raw of (p.notes||'').split(/\r?\n/)){
  const line=raw.trim().replace(/^备注[:：]?\s*/,'');
  if(!line)continue;
  const m=line.match(/^((?:[01]?\d|2[0-3]):[0-5]\d(?::[0-5]\d)?)\s+(.+)$/);
  if(m)rowsAt(m[1])[0].notes.push(m[2]);
  else untimed.push(line);
 }
 if(!times.size&&!untimed.length)return '';
 const body=[];
 for(const [seconds,rows] of [...times].sort(([a],[b])=>a-b)){
  const time=clock(seconds).slice(0,seconds%60?8:5);
  for(const row of rows){
   const bp=row.bloodPressure;
   const cells=[bp? [bp.sbp,bp.dbp].map(v=>v===''||v==null?'—':v).join('/') :null,
    row.heartRate?.value,row.tdcRecords?.value,row.coreTemperature?.value,row.glucose?.value,row.heartHeight?.value];
   body.push(`<tr><th scope="row">${time}</th>${cells.map(v=>v==null||v===''?'<td class="missing">—</td>':'<td>'+esc(v)+'</td>').join('')}
    <td>${row.notes.map(esc).join('<br>')}</td></tr>`);
  }
 }
 for(const note of untimed)body.push('<tr><th scope="row">无时间</th><td colspan="7">'+esc(note)+'</td></tr>');
 return `<div class="row"><h2>测量记录核对</h2><small>已填入 · ${times.size} 个时间点</small></div>
 <div class="scroll"><table aria-label="已填入的测量记录"><thead><tr>
 <th>时间</th><th>血压<small>mmHg</small></th><th>心率<small>bpm</small></th><th>TDC</th>
 <th>腋温<small>℃</small></th><th>血糖<small>mmol/L</small></th><th>相对心脏高度<small>cm</small></th><th>活动与备注</th>
 </tr></thead><tbody>${body.join('')}</tbody></table></div>`;
}
function refreshLabReview(){
 if($('labReview'))$('labReview').innerHTML=labReview();
}
function mergeLab(data){
 const changes={}, conflicts=[];
 const titles={subject:'受试者',feltTemperature:'体感温度',specialNotes:'特殊情况'};
 for(const [key,value] of Object.entries(data.fields)){
  if(!p[key]?.trim())changes[key]=value;
  else if(p[key].trim()!==value)conflicts.push({key,title:titles[key],value});
 }
 const lines=(p.notes||'').split(/\r?\n/);
 const known=new Set(lines.map(s=>s.trim().replace(/^备注[:：]?\s*/,'')));
 for(const note of data.notes){
  if(known.has(note))continue;
  const title=note.split('：')[0];
  const index=lines.findIndex(s=>s.trim().replace(/^备注[:：]?\s*/,'').replace(':','：').startsWith(title+'：'));
  if(index>=0&&/(血压|心率|TDC|腋下核心温度|血糖)$/.test(title)){
   conflicts.push({key:'notes',index,title,value:'备注：'+note});continue;
  }
  known.add(note);
  changes.notes=[changes.notes??p.notes,'备注：'+note].filter(Boolean).join('\n');
 }
 for(const event of data.events||[]){
  if(known.has(event))continue;
  known.add(event);
  changes.notes=[changes.notes??p.notes,event].filter(Boolean).join('\n');
 }
 for(const [key,points] of Object.entries(data.records)){
  const rows=[...(p[key]||[])];
  for(const point of points){
   const index=rows.findIndex(row=>row.time&&sec(row.time)===sec(point.time));
   if(index<0){rows.push(point);changes[key]=rows;continue}
   const keys=Object.keys(recordTypes[key][1]);
   if(keys.some(k=>rows[index][k]!==point[k])){
    conflicts.push({key,index,title:point.time+' '+recordTypes[key][0],value:point});
   }
  }
 }
 return {changes,conflicts};
}
function applyLab(changes,conflicts=[]){
 const keys=Object.keys(changes);
 if(conflicts.length)lab.undo=null;
 if(keys.length){
  lab.undo={};
  for(const key of keys){
   lab.undo[key]={old:p[key],after:JSON.stringify(changes[key])};
   p[key]=changes[key];
  }
  touch();
  updateLab(keys);
 }
 const box=$('labStatus');
 const updated=keys.map(k=>recordTypes[k]?.[0]||({subject:'受试者',notes:'备注',feltTemperature:'体感温度',specialNotes:'特殊情况'})[k]);
 box.textContent=keys.length?'已更新：'+updated.join('、')+'。':conflicts.length?'已保留冲突原值。':'没有新增内容。';
 if(lab.undo)box.insertAdjacentHTML('beforeend',button('撤销','undoLab'));
 lab.conflicts=conflicts;
 conflicts.forEach(({key,index,title,value},i)=>{
  const label=typeof value==='string'?value:Object.keys(recordTypes[key][1]).map(k=>value[k]).join('/');
  box.insertAdjacentHTML('beforeend',`<div>${esc(title)} 冲突 ${button('改用 '+esc(label),'resolveLab:'+i)}</div>`);
 });
 lab.version=sequence;
}
function updateLab(keys){
 refreshLabReview();
 if($('measure'))$('measure').innerHTML=measurements();
 for(const key of keys){
  document.querySelectorAll('[data-path="'+key+'"],[data-path^="'+key+'."]').forEach(el=>{
   if(el.dataset.path===key)el.value=p[key]??'';
   el.animate([{backgroundColor:'#ffc2c8'},{backgroundColor:'transparent'}],1800);
  });
 }
 if(step===2){
  $('crumb').textContent=p.date+' · '+(p.subject||'实验工作台');
  p.groups.forEach((g,i)=>{if($('filename'+i))$('filename'+i).textContent=filename(g)});
  draw();
 }
}
async function recognize(revise=false){
 const input=$('labText'),box=$('labStatus'),btn=document.querySelector('[data-cmd="recognize"]');
 if(lab.reader||lab.request)return msg('正在读取或识别，请稍候');
 if(!input.value.trim()&&!lab.image)return input.focus();
 const body={text:input.value,cloud:$('labCloud').checked};
 if(body.cloud&&lab.image)body.image=lab.image;
 if(revise){
  const edit=$('labInstruction');
  if(!edit.value.trim())return edit.focus();
  Object.assign(body,{rows:lab.rows,instruction:edit.value});
 }
 lab.request=body;
 const controls=[btn,...$('labDraft').querySelectorAll('button,textarea')];
 controls.forEach(el=>el.disabled=true);
 box.textContent=revise?'正在修改表格…':'识别中…';
 try{
  const data=await call('/api/lab-notes','POST',body);
  if(!input.isConnected||lab.request!==body)return;
  if(body.cloud){
   lab.rows=data.rows;lab.instruction='';
   lab.turns=revise?[...lab.turns,body.instruction]:[];
   $('labDraft').innerHTML=draftView();
   box.textContent='';
  }else{
   const {changes,conflicts}=mergeLab(data);
   applyLab(changes,conflicts);
  }
 }catch(e){if(lab.request===body)box.textContent=e.message}
 finally{if(lab.request===body){lab.request=null;controls.forEach(el=>el.disabled=false)}}
}
function common(){
 const legacy=[['基础 TDC','tdc'],['基础收缩压','sbp'],['基础舒张压','dbp']].filter(([,k])=>p[k]!=null&&p[k]!=='');
 return `${labForm()}${field('受试者','subject','text','例如 S001')}
 ${legacy.length?'<small>历史基础值（未记录时间）</small><div class="grid">'+legacy.map(([label,k])=>field(label,k,'number')).join('')+'</div>':''}
 <div class="grid">${field('体感温度','feltTemperature','text','例如 偏热')}${field('特殊情况','specialNotes')}</div>
 <label>自由标注<textarea rows="5" data-path="notes" placeholder="10:00 开始测量&#10;10:05-10:15 加热&#10;备注：室温稳定&#10;相对心脏高度：&#10;13:00: 7&#10;14:00: 8">${esc(p.notes)}</textarea></label>
 <small>每行一项。时间点画虚线，时间段画虚线框；无时间的文字写入备注框。所有 Excel 图表均显示虚线，活动文字按绘图模板显示。</small>`;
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
 ${field('固定方式',`groups.${i}.fix`,'text','例如 绑带')}
 ${field('同步性图例',`groups.${i}.legend`,'text','默认用测头编号')}<div style="align-self:end">${button('＋ 新增编号','probe:'+i)}</div></div>
 <p class="file" id="filename${i}">${esc(filename(g))}</p>${upload(doc.files[g.id]?'替换整组 DAT':'选择本组 DAT',g.id,'dat')}
 ${g.span?`<p class="badge">${esc(g.date)} · ${esc(g.span.join(' – '))}</p><p class="file">${esc(doc.files[g.id]?.join('、'))}</p>`:'<small> 同时选择五环与温度文件</small>'}</div>`).join('')+button('＋ 添加测头','add');
}
const recordTypes={
 glucose:['血糖',{value:'血糖'}],
 tdcRecords:['TDC',{value:'TDC'}],
 bloodPressure:['血压',{sbp:'收缩压',dbp:'舒张压'}],
 coreTemperature:['腋下核心温度',{value:'腋下核心温度 (℃)'}],
 heartRate:['心率',{value:'心率'}],
 heartHeight:['相对心脏高度',{value:'相对心脏高度 (cm)'}]
};
const metrics=['glucose','tdcRecords','bloodPressure','coreTemperature','heartRate'];
const cells=metrics.flatMap(key=>Object.entries(recordTypes[key][1]).map(([field,title])=>({key,field,title})));
let grid=[],interval=15;
function readGrid(){
 const rows=new Map();
 for(const key of metrics){
  const counts={};
  for(const item of p[key]||[]){
   const time=item.time?clock(sec(item.time)):'';
   const id=time+'#'+(counts[time]||0);
   counts[time]=(counts[time]||0)+1;
   if(!rows.has(id))rows.set(id,[time,'','','','','','']);
   cells.forEach((c,j)=>{if(c.key===key)rows.get(id)[j+1]=item[c.field]});
  }
 }
 return [...rows.values()].sort((a,b)=>a[0].localeCompare(b[0]));
}
function saveGrid(){
 for(const key of metrics)p[key]=[];
 for(const row of grid){
  const time=row[0].length===8&&row[0].endsWith(':00')?row[0].slice(0,5):row[0];
  for(const key of metrics){
   const item={time};
   cells.forEach((c,j)=>{if(c.key===key)item[c.field]=row[j+1]});
   if(Object.keys(item).some(k=>k!=='time'&&item[k]!==''))p[key].push(item);
  }
 }
 touch();draw();
}
function gridBody(){
 return grid.map((row,i)=>'<tr>'+row.map((v,j)=>`<td><input type="${j?'number':'time'}" step="${j?'any':'1'}" data-cell="${i}:${j}" aria-label="${j?cells[j-1].title:'时间'}" value="${esc(v)}"></td>`).join('')+
 `<td>${button('删除','gridDrop:'+i)}</td></tr>`).join('');
}
function pasteGrid(text){
 const lines=text.replace(/\r/g,'').split('\n').filter(x=>x.trim());
 if(lines[0]?.split('\t')[0].trim()==='时间')lines.shift();
 if(!lines.length)throw Error('请复制包含时间的测量记录');
 const next=grid.map(r=>r.slice());
 for(const [i,line] of lines.entries()){
  const values=line.split('\t').map(x=>x.trim());
  const time=values.shift().replaceAll('：',':');
  if(!/^([01]?\d|2[0-3]):[0-5]\d(:[0-5]\d)?$/.test(time)||values.length>6||!values.some(Boolean))
   throw Error('粘贴第 '+(i+1)+' 行格式有误：第一列填时间，后接 1–6 列测量值');
  let row=next.find(r=>r[0]&&sec(r[0])===sec(time)&&values.every((v,j)=>!v||r[j+1]===''));
  if(!row){row=[clock(sec(time)),'','','','','',''];next.push(row)}
  values.forEach((v,j)=>{
   if(!v)return;
   if(!Number.isFinite(Number(v)))throw Error('第 '+(i+1)+' 行的'+cells[j].title+'不是数字');
   row[j+1]=Number(v);
  });
 }
 grid=next.sort((a,b)=>sec(a[0])-sec(b[0]));
 saveGrid();grid=readGrid();$('gridBody').innerHTML=gridBody();msg('');
}
function measurements(){
 grid=readGrid();
 const height=(p.heartHeight||[]).map((v,i)=>`<div class="measurement">${field('时间','heartHeight.'+i+'.time','time')}${field('高度 (cm)','heartHeight.'+i+'.value','number')}${button('×','drop:heartHeight:'+i)}</div>`).join('');
 return `<div class="row">${button('＋ 添加一行','gridAdd','primary')}<label>递增 <select id="interval">${[0,5,10,15,30].map(n=>`<option value="${n}" ${n===interval?'selected':''}>${n} 分钟</option>`).join('')}</select></label>
 ${button('按时间整理','gridSort')}${button('粘贴 Excel','gridPaste')}</div>
 <small>未测项留空，血压请成对填写。可按下表列顺序粘贴，重复读数分行保留。</small>
 <textarea id="gridPaste" hidden rows="3" placeholder="在此粘贴 Excel 数据（首列为时间，支持表头）"></textarea>
 <div class="scroll gridScroll"><table id="recordGrid"><thead><tr><th>时间</th>${cells.map(c=>'<th>'+c.title+'</th>').join('')}<th></th></tr></thead><tbody id="gridBody">${gridBody()}</tbody></table></div>
 <details id="heightEditor"><summary>相对心脏高度 · ${p.heartHeight?.length||0} 条</summary><small>全部测头共享，保持至下次变更。也可在自由标注中输入 13:00: 7。</small>${height}${button('＋ 添加高度','point:heartHeight')}</details>`;
}
document.addEventListener('paste',e=>{
 if(!e.target.closest('#recordGrid,#gridPaste'))return;
 const text=e.clipboardData.getData('text/plain');
 if(e.target.id!=='gridPaste'&&!text.includes('\t'))return;
 e.preventDefault();
 try{pasteGrid(text);$('gridPaste').hidden=true}catch(err){msg(err)}
});
function options(){
 p.settings.spikePercent??=30;
 return `<div class="row">${field('OGTT','settings.ogtt','checkbox')}${field('按时间间隔自动分段','settings.auto','checkbox')}</div>
 <div class="grid">${field('基准周期','settings.cycle','number')}${field('间隔阈值（秒）','settings.gap','number')}</div>
 <div class="row">${field('去除孤立光强突变','settings.despike','checkbox')}${field('突变阈值 (%)','settings.spikePercent','number')}</div>
 <small>仅处理同段内前后恢复的单周期异常，按时间插值。影响预览与导出，不修改原 DAT。</small>
 ${button('重新推荐全部基准','reset')}<p class="file">相邻周期间隔大于阈值时开启新段。已手动调整的测头需点击「重新推荐全部基准」应用新设置。</p>
 ${button('编辑绘图样式','editCharts')} ${upload('选择绘图模板','template','json')} ${p.template?button('恢复默认','default'):''}<p class="file">${esc(p.templateName||'内置 · 双测头模板')}</p>`;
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
 $('view').innerHTML=`<div class="work" id="work"><aside>${panel('下载文件','<div id="downloads"></div>','open')}${panel('测头与文件',probes())}${panel('实验信息与标注',common())}${panel('多普勒',doppler())}${panel('处理与模板',options())}</aside>
 <section class="workspace">${panel('测量记录','<div id="measure">'+measurements()+'</div>','open')}<div class="row toolbar">${button('☰','collapse')}<h2>基准预览</h2>${check('linked','联动测头',linked)}${check('raw','扣除前',raw)}${check('third','波长差',third)}${check('bg','血糖',bg)}
 <span id="limits"><input type="number" placeholder="下限" value="${esc(limits[0])}"> – <input type="number" placeholder="上限" value="${esc(limits[1])}"></span></div>
 <div id="charts"></div><div class="card"><div class="row"><h2>基准分段</h2>${button('＋ 分段','split')}${button('刷新预览','refresh')}</div><p class="muted">每个色框内拖动实线选择基准周期，拖动底部菱形调整分界。点击色框可在表格中修改目标时间。</p><div id="segments" class="scroll"></div></div></section></div>`;
 downloads();draw();
}
function sec(t){const [h,m,s=0]=t.split(':').map(Number);return h*3600+m*60+s}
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
// Keep only the current workspace's preview in memory. Match engine._segments;
// ambiguous timelines or invalid settings go back to the server for validation.
function cachedPreview(r,group){
 const {seconds,times,raw}=r,n=seconds.length;
 const {auto,cycle,gap}=p.settings;
 const mid=(seconds[0]+seconds[n-1])/2;
 if(seconds[n-1]-seconds[0]>=86400)return null;
 const manual=group.segments.length>0,cuts=[];
 if(manual){
  let i=0;
  for(const s of group.segments){
   const edge=near(s.start,mid);
   while(i<n&&near(times[i],mid)<edge)i++;
   if(i===n||(cuts.length?i<=cuts.at(-1):i!==0))return null;
   cuts.push(i);
  }
 }else{
  if(!Number.isInteger(cycle)||cycle<1||cycle>n||!(gap>0))return null;
  cuts.push(0);
  if(auto)for(let i=1;i<n;i++)if(seconds[i]-seconds[i-1]-gap>1e-6)cuts.push(i);
 }
 const series=[[],[],[]],segments=[];
 for(let j=0;j<cuts.length;j++){
  const a=cuts[j],b=cuts[j+1]??n;
  const start=manual?group.segments[j].start:times[a];
  const target=manual?group.segments[j].target:times[cuts.length>1?Math.min(a+1,b-1):cycle-1];
  const t=near(target,(seconds[a]+seconds[b-1])/2);
  // At an exact half-day tie the engine prefers the earlier day.
  if(Math.abs(t-(seconds[a]+seconds[b-1])/2)===43200)return null;
  let base=a;
  for(let i=a+1;i<b;i++)if(Math.abs(seconds[i]-t)<Math.abs(seconds[base]-t))base=i;
  segments.push({start,target,actual:times[base],cycle:base+1});
  for(let i=a;i<b;i++){
   for(let k=0;k<2;k++){
    const v=raw[k][i],ref=raw[k][base];
    series[k].push(v==null||ref==null?null:v-ref);
   }
   const x=series[0][i],y=series[1][i];
   series[2].push(x==null||y==null?null:y-x);
  }
 }
 return {...r,segments,series};
}
async function refresh(local=false){
 const token=++previewToken;
 if(local && !p.settings.despike && preview.length && preview.every(r=>!r.filtered&&r.pair===pair) && preview.length===p.groups.length){
  const next=preview.map((r,i)=>cachedPreview(r,p.groups[i]));
  if(next.every(Boolean)){
   preview=next;draw();return; // touch() already scheduled the settings save.
  }
 }
 await flush();
 if(token!==previewToken||step!==2)return;
 const rev=doc.revision;
 try{
  const data=await call(url()+'/preview','POST',{revision:rev,pair});
  if(token!==previewToken||!p||step!==2)return;
  preview=data;msg('');draw();
 }catch(e){
  if(token===previewToken&&$('charts')){preview=[];$('charts').textContent='预览未更新，请检查文件、分段及处理设置。';table()}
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
let pair='35',zoom=null,showEvents=true,showAux=false;
let annotations={events:[],heights:[]},noteKey='';
function loadNotes(start,end){
 const notes=p.notes||'',key=JSON.stringify([notes,start,end]);
 if(noteKey===key)return;
 noteKey=key;annotations={events:[],heights:[]};
 if(!notes.trim())return;
 call('/api/preview-events','POST',{notes,start,end}).then(data=>{
  if(noteKey!==key||!p||step!==2)return;
  annotations=data;draw();
 }).catch(e=>{if(noteKey===key){noteKey='';msg(e)}});
}
function previewTools(){
 const edits=preview.flatMap((r,i)=>r.spikes.map(s=>({...s,group:groupName(i)})));
 const log=preview[0].filtered?`<details class="spikeLog"><summary>孤立光强修正 · ${edits.length} 处（全部环及波长）</summary>
 <div class="scroll">${edits.slice(0,200).map(s=>`<div>${esc(s.group)} · ${s.time} · #${s.cycle} · 环${s.ring} / ${s.wave} nm · ${s.before.toPrecision(5)} → ${s.after.toPrecision(5)}</div>`).join('')||'未检测到符合条件的孤立突变。'}</div>
 ${edits.length>200?'仅列出前 200 处，完整记录见导出文件。':''}</details>`:'';
 return log+`<div class="row timelineTools">
 <label>差分环对 <select id="pair">${['12','13','14','15','23','24','25','34','35','45'].map(v=>`<option ${v===pair?'selected':''}>${v}</option>`).join('')}</select></label>
 ${check('showEvents','实验事件',showEvents)}${check('showAux','TC1 / 相对高度',showAux)}
 ${button('放大','zoomIn')}${zoom?button('←','zoomLeft')+button('→','zoomRight')+button('全程','zoomReset'):''}
 <small>悬停联动读数 · 双击图中位置添加事件</small></div>`;
}
function nearestIndex(list,t){
 let a=0,b=list.length-1;
 while(a<b){
  const m=Math.floor((a+b)/2);
  if(t>(list[m]+list[m+1])/2)a=m+1;else b=m;
 }
 return a;
}
function linkCharts(W,L,R,lo,hi,events,levels){
 const root=$('charts');
 const guides=root.querySelectorAll('.guide');
 for(const svg of root.querySelectorAll('svg')){
  function location(e){
   const box=svg.getBoundingClientRect(),x=(e.clientX-box.left)*W/box.width;
   return x<L||x>R?null:lo+(x-L)*(hi-lo)/(R-L);
  }
  svg.onpointerleave=()=>{
   guides.forEach(g=>g.style.display='none');$('cursorInfo').hidden=true;
  };
  svg.onpointermove=e=>{
   const t=location(e);
   if(t===null||e.buttons)return svg.onpointerleave();
   const x=L+(t-lo)*(R-L)/(hi-lo);
   guides.forEach(g=>{g.style.display='';g.setAttribute('transform',`translate(${x},0)`)});
   const info=[clock(t)+' · 1050 / 1550'+(third?' / 波长差':''),...events.filter(([a,b])=>a<=t+(hi-lo)*5/W&&b>=t-(hi-lo)*5/W).map(v=>v[2])];
   const fmt=v=>v==null?'—':Number(v.toPrecision(5));
   preview.forEach((r,i)=>{
    if(t<r.seconds[0]||t>r.seconds.at(-1))return;
    const j=nearestIndex(r.seconds,t);
    const values=r[raw?'raw':'series'].slice(0,third?3:2).map(c=>fmt(c[j]));
    info.push(groupName(i)+' '+r.times[j]+' · '+values.join(' / ')+(showAux?' · TC1 '+fmt(r.tc1[j])+'℃':''));
   });
   const level=levels.findLast(pt=>pt[0]<=t);
   if(showAux&&level)info.push('相对高度 '+level[1]+' cm');
   for(const row of grid){
    if(!row[0]||Math.abs(near(row[0],t)-t)>(hi-lo)*6/W)continue;
    info.push(row[0]+' '+cells.map((c,j)=>row[j+1]!==''?c.title+' '+row[j+1]:'').filter(Boolean).join(' · '));
   }
   const box=$('cursorInfo');box.textContent=info.join('\n');box.hidden=false;
   box.style.left=Math.max(4,Math.min(innerWidth-box.offsetWidth-8,e.clientX+14))+'px';
   box.style.top=Math.max(4,Math.min(innerHeight-box.offsetHeight-8,e.clientY+14))+'px';
  };
  svg.ondblclick=e=>{
   const t=location(e);
   if(t===null||e.target.closest('.drag,.boundary'))return;
   const text=prompt(clock(t)+' · 添加实验事件')?.trim();
   if(!text)return;
   p.notes=[clock(t)+' '+text,p.notes].filter(Boolean).join('\n');
   document.querySelector('[data-path="notes"]').value=p.notes;
   touch();draw();
  };
 }
}
function draw(){
 if(!$('charts'))return;
 table();
 if(!preview.length||preview.length!==p.groups.length){$('charts').textContent='正在读取测头数据…';return}
 const glucose=bg?p.glucose.filter(a=>a.time&&a.value!=='').map(a=>[sec(a.time),Number(a.value)]):[];
 const start=Math.min(...preview.map(r=>r.seconds[0])),end=Math.max(...preview.map(r=>r.seconds.at(-1)));
 glucose.forEach(pt=>pt[0]=near(clock(pt[0]),(start+end)/2));glucose.sort((a,b)=>a[0]-b[0]);
 loadNotes(start,end);
 const fullLo=Math.min(start,glucose[0]?.[0]??start),fullHi=Math.max(end,glucose.at(-1)?.[0]??end,fullLo+1);
 if(zoom&&(zoom[0]<fullLo||zoom[1]>fullHi))zoom=null;
 const [lo,hi]=zoom||[fullLo,fullHi];
 const events=showEvents?annotations.events.filter(([a,b])=>a<=hi&&b>=lo):[];
 const levels=[...(p.heartHeight||[]),...annotations.heights].filter(v=>v.time&&v.value!=='')
  .map(v=>[near(v.time,(start+end)/2),Number(v.value)]).sort((a,b)=>a[0]-b[0]);
 // Draw the change at the recorded instant, not at the next optical cycle.
 const heightPoints=levels.filter(([t])=>t>=start&&t<=end);
 const initial=levels.findLast(([t])=>t<start);
 if(initial)heightPoints.unshift([start,initial[1]]);
 if(heightPoints.length)heightPoints.push([end,heightPoints.at(-1)[1]]);
 const heights=[heightPoints.map(pt=>pt[1])];
 const W=Math.max(560,$('charts').clientWidth-34),L=64,R=W-54,X=t=>L+(t-lo)/(hi-lo)*(R-L);
 const base=limits[0]===''?Math.min(0,...glucose.map(a=>a[1])):+limits[0];
 const top=limits[1]===''?Math.max(base+1,...glucose.map(a=>a[1])):+limits[1];
 const G=v=>148-(v-base)/(top-base||1)*132;
 const {seconds,segments,times}=preview[active];
 const segmentColor=j=>['#087e83','#b56419','#7055b5'][j%3];
 const first=seconds[0],last=seconds.at(-1),mid=(first+last)/2;
 const edges=segments.map((s,j)=>j?near(s.start,mid):first);
 edges.push(last);
 // Match the engine's whole-second boundaries, including midnight rollover.
 let cursor=0;
 const cuts=segments.map((s,j)=>{
  while(j && cursor<times.length && near(times[cursor],mid)<edges[j])cursor++;
  return cursor;
 });
 cuts.push(times.length);
 const line=(x,y,a,b,stroke,extra='')=>`<line x1="${x}" y1="${y}" x2="${a}" y2="${b}" stroke="${stroke}" ${extra}/>`;
 const label=(x,y,t,color='#71828a',anchor='middle')=>`<text x="${x}" y="${y}" text-anchor="${anchor}" fill="${color}">${t}</text>`;
 let html=`<div class="row toolbar"><small>编辑测头</small><select id="active">${p.groups.map((g,i)=>`<option value="${i}" ${active===i?'selected':''}>${esc(groupName(i))}</option>`).join('')}</select>`+p.groups.map((g,i)=>`<span class="legend"><i style="background:${colors[i%colors.length]}"></i>${esc(groupName(i))}</span>`).join('')+(glucose.length?'<span class="legend"><i style="background:#bd4470"></i>血糖 · 右轴</span>':'')+'</div>';
 html+=previewTools()+'<div id="cursorInfo" hidden></div>';
 if(events.length)html+='<div class="eventList">'+events.map(([a,b,t])=>`<span>${clock(a)}${b>a?'–'+clock(b):''} · ${esc(t)}</span>`).join('')+'</div>';
 const tracks=['1050','1550','1550-1050'].slice(0,third?3:2).map((w,k)=>['Diff'+preview[0].pair+' '+w,preview.map(r=>r[raw?'raw':'series'][k])]);
 if(showAux){
  tracks.push(['测头温度 TC1 (℃)',preview.map(r=>r.tc1)]);
  if(heightPoints.length)tracks.push(['相对心脏高度 (cm)',heights]);
 }
 tracks.forEach(([title,data],k)=>{
 const spectral=title.startsWith('Diff');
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
 svg+=`<clipPath id="plot${k}"><rect x="${L-8}" y="-4" width="${R-L+16}" height="164"/></clipPath><g clip-path="url(#plot${k})">`;
 for(const [a,b,t] of events){
  const x=X(a),right=X(b);
  svg+=`<g class="eventMark" pointer-events="none"><title>${esc(t)}</title>`+
   (a===b?line(x,14,x,148,'#b35313','stroke-dasharray="4 3"'):`<rect x="${x}" y="14" width="${right-x}" height="134" fill="#eb9b2b" fill-opacity=".10" stroke="#b35313" stroke-dasharray="4 3"/>`)+
   label(Math.max(L,x)+3,28,esc(t),'#a64909','start')+'</g>';
 }
 data.forEach((list,i)=>{
  let d='',pen='M';list.forEach((y,j)=>{
   if(y==null){pen='M';return}
   const x=X(data===heights?heightPoints[j][0]:preview[i].seconds[j]).toFixed(2);
   if(pen==='L'&&data===heights)d+='H'+x;
   d+=pen+x+' '+Y(y).toFixed(2);pen='L';
  });
  svg+=`<path d="${d}" stroke="${colors[i%colors.length]}" stroke-width="1.8" fill="none"/>`;
 });
 if(glucose.length)svg+=`<clipPath id="clip${k}"><rect x="${L-4}" width="${R-L+8}" y="12" height="140"/></clipPath><g clip-path="url(#clip${k})"><polyline points="${glucose.map(([t,v])=>X(t)+','+G(v)).join(' ')}" fill="none" stroke="#bd4470"/>${glucose.map(([t,v])=>`<circle cx="${X(t)}" cy="${G(v)}" fill="#bd4470" r="3.5"><title>${clock(t)} · ${v}</title></circle>`).join('')}</g>`;
 if(spectral)segments.forEach((s,j)=>{
  const color=segmentColor(j);
  if(segments.length>1){
   const left=X(edges[j]),right=X(edges[j+1]);
   const width=Math.max(2,right-left);
   const caption='基准 '+(j+1);
   svg+=`<g class="baseline-box" data-index="${j}" cursor="pointer">
    <title>${caption} · ${s.start} – ${segments[j+1]?.start??clock(last)} · 实际匹配 ${s.actual}</title>
    <rect x="${left}" y="12" width="${width}" height="137" stroke="${color}" fill="${color}" fill-opacity=".07"/>
    ${width>=48?label(left+width/2,10,width>=155?caption+' · '+s.actual+' #'+s.cycle:caption,color):''}
   </g>`;
  }
 });
 if(spectral)segments.forEach((s,j)=>{
  const x=X(seconds[s.cycle-1]),color=segmentColor(j);
  svg+=`<g class="drag" data-index="${j}" transform="translate(${x},0)">${line(0,14,0,142,color,'stroke-width="2"')}<path d="M-6 12H6L0 20Z" fill="${color}"/><rect x="-8" y="12" width="16" height="130" fill="transparent"/><title>基准 ${j+1} · ${s.actual} · 第 ${s.cycle} 周期</title></g>`;
  if(j)svg+=`<g class="boundary" data-index="${j}" transform="translate(${X(edges[j])},0)" style="cursor:ew-resize;touch-action:none">
   ${line(0,12,0,148,'#455763','stroke-dasharray="4 4" pointer-events="none"')}
   <path d="M0 141L7 148L0 155L-7 148Z" fill="#455763"/><rect x="-10" y="140" width="20" height="18" fill="transparent"/><title>拖动分界 · ${s.start}</title></g>`;
 });
 svg+='</g><g class="guide" style="display:none" pointer-events="none">'+line(0,13,0,149,'#193945')+'</g>';
 html+=`<div class="card chart"><h3>${title}</h3><svg viewBox="0 0 ${W} 180">${svg}</svg></div>`;
 });
 $('charts').innerHTML=html;
 linkCharts(W,L,R,lo,hi,events,levels);
 for(const btn of $('charts').querySelectorAll('[data-cmd^="zoom"]'))btn.onclick=()=>{
  const cmd=btn.dataset.cmd;
  const width=cmd==='zoomIn'?Math.min(hi-lo,Math.max(1,(hi-lo)/2)):hi-lo;
  const offset=cmd==='zoomLeft'?-width/2:cmd==='zoomRight'?width/2:width/2;
  const a=Math.max(fullLo,Math.min(fullHi-width,lo+offset));
  zoom=cmd==='zoomReset'?null:[a,a+width];draw();
 };
 document.querySelectorAll('.baseline-box').forEach(node=>node.onclick=()=>{
  document.querySelector(`[data-seg="${active}:${node.dataset.index}:target"]`)?.focus();
 });
 document.querySelectorAll('.drag,.boundary').forEach(node=>node.onpointerdown=e=>{
  e.preventDefault();const j=+node.dataset.index,box=node.ownerSVGElement.getBoundingClientRect();
  const boundary=node.classList.contains('boundary');
  const peers=document.querySelectorAll(`.${boundary?'boundary':'drag'}[data-index="${j}"]`);
  node.setPointerCapture(e.pointerId);
  let value;
  node.onpointermove=ev=>{
   const pointer=(ev.clientX-box.left)*W/box.width;
   const t=lo+(pointer-L)/(R-L)*(hi-lo);
   let x;
   if(boundary){
    // Keep at least one cycle on each side.
    const min=near(times[cuts[j-1]],mid)+1,max=near(times[cuts[j+1]-1],mid);
    const edge=Math.max(min,Math.min(max,Math.round(t)));
    value=clock(edge);x=X(edge);
    for(const index of [j-1,j]){
     const left=index===j?x:X(edges[index]),right=index===j?X(edges[index+1]):x;
     document.querySelectorAll(`.baseline-box[data-index="${index}"]`).forEach(group=>{
      const rect=group.querySelector('rect');
      rect.setAttribute('x',left);
      rect.setAttribute('width',Math.max(2,right-left));
      const caption=group.querySelector('text');
      if(caption){
       caption.setAttribute('x',(left+right)/2);
       caption.style.visibility=caption.getComputedTextLength()>right-left?'hidden':'visible';
      }
     });
    }
   }else{
    let a=cuts[j],b=cuts[j+1]-1;
    while(a<b){
     const m=Math.floor((a+b)/2);
     if(t>(seconds[m]+seconds[m+1])/2)a=m+1;else b=m;
    }
    value=times[a];x=X(seconds[a]);
   }
   peers.forEach(n=>n.setAttribute('transform',`translate(${x},0)`));
  };
  node.onpointerup=async()=>{
   node.onpointermove=null;
   if(value)try{edit(active,j,boundary?'start':'target',value);await refresh(true)}catch(e){draw();msg(e)}
  };
  node.onpointercancel=draw;
 });
}
async function editCharts(){
 const project=p, template=p.template||await call('/api/chart-template');
 if(project!==p)return;
 const dialog=document.createElement('dialog');
 dialog.className='chart-editor';
 dialog.innerHTML='<div class="row"><b>绘图样式</b><span class="grow"></span><button>取消</button><button class="primary">应用到当前实验</button></div><iframe title="绘图样式编辑器"></iframe>';
 const frame=dialog.querySelector('iframe'), [cancel,apply]=dialog.querySelectorAll('button');
 apply.disabled=true;
 cancel.onclick=()=>dialog.close();
 dialog.onclose=()=>dialog.remove();
 frame.onload=()=>{
  try{
   frame.contentWindow.loadTemplate(template);
   apply.disabled=false;
  }catch(e){alert('无法打开模板：'+e.message);dialog.close()}
 };
 apply.onclick=async()=>{
  apply.disabled=true;
  try{
   const config=frame.contentWindow.readTemplate();
   await call('/api/chart-template','POST',config);
   if(!dialog.open||project!==p)return;
   p.template=config;p.templateName='自定义 · '+(config.template_type==='dual_probe'?'双测头模板':'绘图模板');
   dialog.close();touch();render();
  }catch(e){alert(e.message)}finally{apply.disabled=false}
 };
 frame.src='/static/chart_editor.html';
 document.body.append(dialog);
 dialog.showModal();
}
function showAIStatus(s){
 $('aiSettings').hidden=!s.local;
 $('aiDelete').hidden=!s.saved;
 $('aiSource').textContent=s.saved?'已配置 · 服务器加密保存':s.environment?'已配置 · 环境变量':'尚未配置共享 Key';
}
const aiPath='/api/ai-settings';
call(aiPath).then(showAIStatus).catch(()=>{});
$('aiDialog').onclose=()=>{
 $('aiKey').value=$('aiCode').value=$('aiMessage').textContent='';
};
async function configureAI(action){
 const message=$('aiMessage'),key=$('aiKey').value.trim(),code=$('aiCode').value.trim();
 if(!code)return $('aiCode').focus();
 if(action==='save'&&!key)return $('aiKey').focus();
 if(action==='delete'&&!confirm('删除已保存的共享 Key？若服务器配置了环境变量，将恢复使用环境变量。'))return;
 const controls=$('aiDialog').querySelectorAll('button,input');
 controls.forEach(el=>el.disabled=true);
 message.className='';message.textContent='处理中…';
 try{
  const result=await call(aiPath,'POST',{action,key:action==='delete'?'':key,code});
  showAIStatus(result);
  if(action!=='test')$('aiKey').value='';
  message.textContent=action==='save'?'已保存，立即生效。':action==='delete'?'已删除。':key?'新 Key 连接成功，尚未保存。':'当前配置连接成功。';
 }catch(e){
  message.className='failed';
  message.textContent=e.message==='未授权操作'?'管理码错误或非本机访问':e.message;
 }finally{controls.forEach(el=>el.disabled=false)}
}
async function command(cmd){
 const [action,arg,num]=cmd.split(':'),i=Number(arg);
 msg('');
 if(['next','export','home'].includes(action)&&!await allowDraftSkip(action))return;
 switch(action){
 case 'removeImage':return setLabImage(null);
 case 'aiSettings':showAIStatus(await call(aiPath));$('aiDialog').showModal();return;
 case 'aiClose':$('aiDialog').close();return;
 case 'aiSave':return configureAI('save');
 case 'aiTest':return configureAI('test');
 case 'aiDelete':return configureAI('delete');
 case 'recognize':return recognize();
 case 'reviseLab':return recognize(true);
 case 'confirmLab':return confirmLab();
 case 'discardLab':return clearDraft();
 case 'resolveLab':{
  if(sequence!==lab.version)throw Error('数据已修改，请重新识别');
  const {key,index,value}=lab.conflicts[i];
  if(!lab.undo){
   lab.undo={};
   $('labStatus').insertAdjacentHTML('beforeend',button('撤销','undoLab'));
  }
  if(!lab.undo[key])lab.undo[key]={old:p[key]};
  if(index==null)p[key]=value;
  else if(key==='notes'){
   const lines=p.notes.split(/\r?\n/);
   lines[index]=value;p.notes=lines.join('\n');
  }else p[key]=p[key].map((row,j)=>j===index?value:row);
  lab.undo[key].after=JSON.stringify(p[key]);
  touch();updateLab([key]);lab.version=sequence;
  document.querySelector('[data-cmd="resolveLab:'+i+'"]').parentElement.remove();
  return;
 }
 case 'undoLab':{
  const restored=[],skipped=[];
  for(const [key,{old,after}] of Object.entries(lab.undo)){
   if(JSON.stringify(p[key])!==after){skipped.push(key);continue}
   p[key]=old;restored.push(key);
  }
  if(restored.length){touch();updateLab(restored)}
  lab.undo=null;
  $('labStatus').textContent=skipped.length?'已跳过后续修改的字段，其余已撤销':'已撤销';
  return;
 }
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
  await flush();
  preview=await call(url()+'/preview','POST',{revision:doc.revision,pair});
  p.ready=true;step=2;touch();render();return flush();
 case 'add':{
  const last=p.groups.at(-1);
  p.groups.push({id:uid(),name:last?.name||'光谱实验',probe:'',site:'',fix:last?.fix||'',legend:'',segments:[]});
  previewToken++;preview=[];p.ready=false;step=1;touch();render();return;
 }
 case 'remove':
  if(!confirm('移除该组及其原始 DAT？'))return;
  p.groups.splice(i,1);active=0;preview=[];if(!p.groups.length){step=1;p.ready=false}
  touch();render();if(step===2)await refresh();return;
 case 'gridPaste':$('gridPaste').hidden=false;$('gridPaste').focus();return;
 case 'gridAdd':{
  const last=grid.at(-1)?.[0];
  const start=p.groups.find(g=>g.span?.[0])?.span[0]||new Date().toTimeString().slice(0,5);
  grid.push([last?clock(sec(last)+60*interval):clock(sec(start)),'','','','','','']);
  $('gridBody').innerHTML=gridBody();$('gridBody').rows[grid.length-1].cells[1].firstChild.focus();return;
 }
 case 'gridDrop':case 'gridSort':
  if(action==='gridDrop'){grid.splice(i,1);saveGrid()}
  else{grid=readGrid();saveGrid()}
  $('gridBody').innerHTML=gridBody();return;
 case 'point':case 'drop':
  if(action==='point'){
   const row={time:p.heartHeight?.at(-1)?.time||p.groups[0]?.span?.[0]?.slice(0,5)||new Date().toTimeString().slice(0,5)};
   for(const key of Object.keys(recordTypes[arg][1]))row[key]='';
   (p[arg]??=[]).push(row);
  }else p[arg].splice(Number(num),1);
  touch();$('measure').innerHTML=measurements();$('heightEditor').open=true;draw();return;
 case 'clear':return files('doppler',null);
 case 'editCharts':return editCharts();
 case 'default':delete p.template;delete p.templateName;touch();render();return;
 case 'collapse':$('work').classList.toggle('closed');draw();return;
 case 'reset':
  if(!confirm('将按当前设置重新推荐全部测头的基准，覆盖已有手动分段？'))return;
  p.groups.forEach(g=>g.segments=[]);touch();return refresh(true);
 case 'split':{
  const value=prompt('新分段起点（追加到最后，HH:MM:SS）');
  if(!value)return;
  if(!/^([01]\d|2[0-3]):[0-5]\d:[0-5]\d$/.test(value))throw Error('请使用 HH:MM:SS 格式');
  edit(active,0,'split',value);table();return refresh(true);
 }
 case 'cut':edit(i,+num,'delete');table();return refresh(true);
 case 'retry':await flush();if(step===2)await refresh();return;
 case 'refresh':return refresh();
 case 'export':return exportExcel();
 }
}
document.addEventListener('click',e=>{
 const btn=e.target.closest('button');
 if(btn&&!$('view').inert)command(btn.dataset.cmd||btn.id).catch(msg);
});
document.addEventListener('paste',e=>{
 if(e.target.id!=='labText'||!lab.cloud)return;
 const file=e.clipboardData?.files[0];
 if(file){e.preventDefault();setLabImage(file)}
});
document.addEventListener('input',e=>{
 const t=e.target,path=t.dataset.path;
 if(t.id==='labText'){lab.text=t.value;clearDraft()}
 if(t.id==='labCloud'){
  lab.cloud=t.checked;lab.image='';lab.reader=null;clearDraft();
  $('labImage').innerHTML=imageControls();
 }
 if(t.id==='labInstruction')lab.instruction=t.value;
 if(t.dataset.cell){
  const [i,j]=t.dataset.cell.split(':').map(Number);
  grid[i][j]=j&&t.value!==''?Number(t.value):t.value;
  saveGrid();return;
 }
 if(!path)return;
 const [obj,key]=access(path);
 obj[key]=t.type==='checkbox'?t.checked:t.type==='number'&&t.value!==''?Number(t.value):t.type==='time'?t.value.slice(0,5):t.value;
 if(path==='notes')refreshLabReview();
 touch();
 if(path.startsWith('groups.')||path==='subject')p.groups.forEach((g,i)=>{if($('filename'+i))$('filename'+i).textContent=filename(g)});
});
document.addEventListener('change',async e=>{
 const t=e.target;
 try{
  if(t.id==='labFile'&&t.files.length){
   const file=t.files[0];t.value='';return setLabImage(file);
  }
  if(t.dataset.upload&&t.files.length){
   if(t.dataset.upload==='template'){
    const f=t.files[0],template=JSON.parse(await f.text());
    if(!Array.isArray(template.charts))throw Error('模板需要包含 charts 列表');
    p.template=template;p.templateName=f.name;touch();render();
   }else{
    const list=Array.from(t.files);
    t.value='';
    return await files(t.dataset.upload,list);
   }
   t.value='';return;
  }
  if(t.dataset.seg){
   if(!t.value)throw Error('请填写有效时间');
   const [i,j,k]=t.dataset.seg.split(':');
   edit(+i,+j,k,t.value.length===5?t.value+':00':t.value);table();return await refresh(true);
  }
  if(step!==2)return;
  if(t.dataset.cell)return;
  if(t.id==='interval'){interval=Number(t.value);return}
  if(t.dataset.path?.startsWith('settings.'))return await refresh(!['settings.despike','settings.spikePercent'].includes(t.dataset.path));
  if(t.id==='pair'){pair=t.value;return await refresh()}
  if(t.id==='showEvents')showEvents=t.checked;
  if(t.id==='showAux')showAux=t.checked;
  if(t.id==='linked')linked=t.checked;
  if(t.id==='active')active=+t.value;
  if(t.id==='bg')bg=t.checked;
  if(t.id==='third')third=t.checked;
  if(t.id==='raw')raw=t.checked;
  if(t.parentElement.id==='limits')limits=Array.from($('limits').children,n=>n.value);
  if(!t.dataset.path||t.dataset.path==='notes'||t.dataset.path.startsWith('heartHeight.')||t.dataset.path.startsWith('groups.'))draw();
 }catch(e){msg(e)}
});
window.addEventListener('beforeunload',e=>{if(dirty||lab.rows?.length){e.preventDefault();e.returnValue=''}});
window.onresize=()=>{if(step===2&&p)draw()};
home().catch(msg);
