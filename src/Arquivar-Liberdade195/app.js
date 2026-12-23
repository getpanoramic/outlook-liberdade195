'use strict';
const $=id=>document.getElementById(id);let proposal=null,identity=null,version=0,working=false;
const token=document.querySelector('meta[name="lib195-token"]').content;
function status(text,error=false){$('status').textContent=text;$('status').className=error?'error':''}
function key(){const i=Office.context.mailbox.item;return i&&i.internetMessageId}
async function api(route,data){const r=await fetch('/api/'+route,{method:'POST',headers:{'Content-Type':'application/json','X-Lib195-Token':token},body:JSON.stringify(data)});const d=await r.json();if(!r.ok)throw Error(d.error||'Falha de comunicação.');return d}
function updateQuestion(){const create=$('newName').value.trim(),count=proposal&&proposal.batch?proposal.count:1,label=count>1?'os '+count+' emails selecionados':'este email';$('question').textContent=create?'Criar «'+create+'» dentro de «'+$('folder').value.replaceAll('%2F','/')+'» e mover '+label+' para lá?':'Mover '+label+' para «'+$('folder').value.replaceAll('%2F','/')+'»?';$('confirm').textContent=create?'Criar pasta e mover'+(count>1?' '+count+' emails':''):'Confirmar e mover'+(count>1?' '+count+' emails':'')}
function invalidate(){version++;proposal=null;identity=null;$('proposal').hidden=true;$('analyze').hidden=false;status('A seleção mudou. Clique em «Atualizar seleção».');}
function selectionSignature(items){return JSON.stringify(items.map(m=>[m.internetMessageId,m.subject]).sort((a,b)=>a[0].localeCompare(b[0])))}
function selectedMessages(required=false){return new Promise((resolve,reject)=>{
 const mailbox=Office.context.mailbox;
 if(typeof mailbox.getSelectedItemsAsync!=='function'){if(required)reject(Error('Atualize o suplemento para ativar a seleção múltipla.'));else resolve(null);return}
 let done=false;const finish=(value,error,fatal=false)=>{if(done)return;done=true;clearTimeout(timer);if(error&&(required||fatal))reject(error);else resolve(value)};
 const timer=setTimeout(()=>finish(null,Error('O Outlook não respondeu à leitura da seleção.')),3000);
 try{mailbox.getSelectedItemsAsync(result=>{
  if(result.status!==Office.AsyncResultStatus.Succeeded){finish(null,Error('Atualize o suplemento no Outlook para permitir a seleção múltipla.'));return}
  const items=result.value||[];
  if(items.some(m=>String(m.itemMode||'read').toLowerCase()!=='read'||!m.internetMessageId)){finish(null,Error('A seleção contém um rascunho ou um email sem identificação.'),true);return}
  finish(items.map(m=>({internetMessageId:m.internetMessageId,subject:m.subject||''})));
 })}catch(e){finish(null,e)}
})}
function renderProposal(d){
 proposal=d;$('confirm').hidden=false;$('cancel').hidden=false;$('subject').textContent=d.subject;$('messageList').replaceChildren();$('messageList').hidden=!d.batch;
 if(d.batch){for(const m of d.messages){const li=document.createElement('li');li.textContent=m.subject||'(Sem assunto)';$('messageList').append(li)}}
 $('destination').textContent=(d.suggestion.path+(d.suggestion.newName?'/'+d.suggestion.newName:'')).replaceAll('%2F','/');$('reason').textContent=d.suggestion.reason;$('engine').textContent=d.suggestion.engine+' · confiança '+d.suggestion.confidence;
 const preferred=[d.suggestion.path,...(d.suggestion.alternatives||[])];const rank=path=>{const i=preferred.indexOf(path);return i<0?10000:i};
 $('folder').replaceChildren();for(const f of d.folders.sort((a,b)=>rank(a.path)-rank(b.path)||a.path.localeCompare(b.path,'pt'))){const option=document.createElement('option');option.value=f.path;option.textContent=(f.path===d.suggestion.path?'Sugerida: ':preferred.includes(f.path)?'Alternativa: ':'')+f.path.replaceAll('%2F','/');$('folder').append(option)}$('folder').value=d.suggestion.path;$('newName').value=d.suggestion.newName;updateQuestion();$('proposal').hidden=false;$('analyze').hidden=!!d.batch;status(d.suggestion.confidence==='baixa'?'Sugestão incerta: confirme a pasta de destino.':'Confirme o destino ou escolha outra pasta.');
}
function currentBody(item){return new Promise(resolve=>{
 let done=false;const finish=value=>{if(done)return;done=true;clearTimeout(timer);resolve(value)};
 const timer=setTimeout(()=>finish(''),1200);
 try{if(!item.body||typeof item.body.getAsync!=='function'){finish('');return}item.body.getAsync('text',result=>finish(result.status===Office.AsyncResultStatus.Succeeded?String(result.value||'').slice(0,14000):''))}catch(_){finish('')}
})}
async function analyze(forceAI=false){if(working)return;working=true;const v=++version;proposal=null;$('proposal').hidden=true;$('analyze').disabled=true;
 const waitMessage=setTimeout(()=>{if(working&&v===version)status('A analisar o contexto do email…')},7000);
 try{const selection=await selectedMessages();if(v!==version)return;const account=Office.context.mailbox.userProfile.emailAddress;
 if(selection&&selection.length>1){
  if(selection.length>100)throw Error('Selecione no máximo 100 emails.');
  identity={batch:true,signature:selectionSignature(selection)};status('A identificar uma pasta para os '+selection.length+' emails…');const d=await api('analyze-batch',{account,messages:selection});if(v!==version)return;renderProposal(d);return;
 }
 if(selection&&selection.length===0)throw Error('Selecione pelo menos um email.');
 const item=Office.context.mailbox.item;if(!item||!item.internetMessageId)throw Error('Selecione um email recebido ou enviado.');const selected={internetMessageId:item.internetMessageId,account,subject:item.subject};identity=selected;status(forceAI?'A pedir uma nova análise à IA…':'A identificar a pasta de destino…');const body=await currentBody(item);if(v!==version||key()!==selected.internetMessageId)return;const d=await api('analyze',{...selected,mailData:{body,senderEmail:(item.from&&item.from.emailAddress)||'',attachments:(item.attachments||[]).map(a=>a.name||'').slice(0,30)},forceAI,refresh:forceAI});if(v!==version||key()!==selected.internetMessageId)return;renderProposal(d);
 }catch(e){status(e.message,true);$('analyze').hidden=false}finally{clearTimeout(waitMessage);working=false;$('analyze').disabled=false}}
$('folder').addEventListener('change',()=>{$('newName').value='';updateQuestion()});$('newName').addEventListener('input',updateQuestion);$('analyze').addEventListener('click',()=>analyze(true));$('cancel').addEventListener('click',()=>{proposal=null;$('proposal').hidden=true;status('Cancelado. O email não foi movido.');});
$('refreshSelection').addEventListener('click',()=>analyze(false));
$('confirm').addEventListener('click',async()=>{if(working||!proposal||!identity)return;const approved=proposal,approvedIdentity=identity;working=true;$('confirm').disabled=true;$('analyze').disabled=true;$('cancel').disabled=true;$('refreshSelection').disabled=true;const v=version;
 try{
  const selection=await selectedMessages(!!approved.batch);
  if(v!==version)throw Error('A seleção mudou. Atualize a seleção.');
  if(approved.batch){if(!selection||selectionSignature(selection)!==approvedIdentity.signature)throw Error('A seleção mudou. Atualize a seleção antes de mover.');}
  else if(key()!==approvedIdentity.internetMessageId||(selection&&(selection.length!==1||selection[0].internetMessageId!==approvedIdentity.internetMessageId)))throw Error('A seleção mudou. Atualize a seleção antes de mover.');
  status(approved.batch?'A mover os '+approved.count+' emails…':'A mover o email…');const d=await api('confirm',{proposalId:approved.proposalId,internetMessageId:approvedIdentity.internetMessageId,confirmed:true,path:$('folder').value,newName:$('newName').value.trim()});proposal=null;$('proposal').hidden=true;
  if(d.batch){status(d.moved+' de '+d.count+' emails movidos'+(d.skipped?' · '+d.skipped+' já estavam na pasta':'')+(d.failed?' · '+d.failed+' não foram movidos':'')+'. Destino: '+d.path.replaceAll('%2F','/'),d.failed>0);$('messageList').replaceChildren();for(const r of d.results.filter(r=>r.status==='failed')){const li=document.createElement('li');li.textContent=r.subject+': '+r.error;$('messageList').append(li)}$('messageList').hidden=!d.failed;if(d.failed){$('subject').textContent='Emails não movidos';$('proposal').hidden=false;$('confirm').hidden=true;$('cancel').hidden=true;}}
  else status((d.alreadyThere?'O email já estava nesta pasta: ':'Email arquivado em: ')+d.path.replaceAll('%2F','/'));
 }catch(e){if(v===version)status(e.message,true)}finally{working=false;$('confirm').disabled=false;$('analyze').disabled=false;$('cancel').disabled=false;$('refreshSelection').disabled=false}});
let started=false;
function report(kind,message){if(window.lib195Report)window.lib195Report(kind,message)}
async function startOutlook(info){
 if(started)return;
 if(!window.Office||!Office.context||!Office.context.mailbox){
  if(info&&info.host===null){window.lib195Started=true;status('Abra este suplemento a partir de um email no Outlook.');}
  return;
 }
 started=true;window.lib195Started=true;report('ready','Ligação ao Outlook estabelecida');
 // ItemChanged is optional in unpinned task panes. It must never prevent analysis.
 try{if(typeof Office.context.mailbox.addHandlerAsync==='function'&&Office.EventType.ItemChanged){Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged,invalidate,function(result){if(result.status===Office.AsyncResultStatus.Failed)report('event',result.error&&result.error.message)})}}catch(e){report('event',e.message)}
 try{if(typeof Office.context.mailbox.addHandlerAsync==='function'&&Office.EventType.SelectedItemsChanged)Office.context.mailbox.addHandlerAsync(Office.EventType.SelectedItemsChanged,invalidate)}catch(e){report('event',e.message)}
 await analyze();
}
status('A estabelecer ligação ao Outlook…');report('app','Código da aplicação carregado');
try{
 if(!window.Office)throw Error('A biblioteca Office.js não carregou.');
 Office.initialize=function(){startOutlook().catch(e=>{status(e.message,true);report('init',e.message)})};
 if(typeof Office.onReady==='function'){Office.onReady(startOutlook).catch(e=>{status('Falha na ligação ao Outlook: '+e.message,true);report('init',e.message)})}
 const poll=setInterval(()=>{if(started){clearInterval(poll);return}if(Office.context&&Office.context.mailbox&&Office.context.mailbox.item)startOutlook().catch(e=>{status(e.message,true);report('init',e.message)})},500);
 setTimeout(()=>clearInterval(poll),25000);
}catch(e){status(e.message,true);report('init',e.message)}
