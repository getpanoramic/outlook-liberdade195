'use strict';
function retainDestination(previous,request,messages,folders,validateDecision){
 if(!previous||Date.now()-previous.time>600000)throw Error('A proposta anterior expirou. Volte a abrir a janela.');
 const containsSeed=previous.batch?previous.messages.some(m=>m.internetMessageId===request.internetMessageId):previous.mail.internetMessageId===request.internetMessageId;
 if(previous.account!==request.account||!containsSeed||!messages.some(m=>m.internetMessageId===request.internetMessageId))throw Error('A proposta anterior não pertence a este email e conversa.');
 const selected=validateDecision({path:request.path,newName:request.newName,reason:previous.suggestion.reason,confidence:previous.suggestion.confidence},folders);
 const changed=request.userChoice===true||selected.path!==previous.suggestion.path||selected.newName!==previous.suggestion.newName;
 if(!previous.reviewed&&!previous.retained&&!changed)return null;
 if(selected.newName&&folders.some(f=>f.path===selected.path+'/'+selected.newName)){selected.path+='/'+selected.newName;selected.newName='';}
 return {...selected,engine:'Destino preservado',reason:'Mantido o destino '+(previous.reviewed?'revisto com IA':'escolhido por si')+' ao incluir a conversa. Confirme se se aplica a todos os '+messages.length+' emails.'};
}
module.exports={retainDestination};

function validateSnapshot(snapshot,request,storeId){
 const {validateMessages}=require('./batch.cjs');const {normalizeSender}=require('./learning.cjs');
 const text=(s,max)=>typeof s==='string'&&s.length>0&&s.length<=max;
 if(!snapshot||snapshot.storeId!==storeId||!text(snapshot.seedId,8192)||!text(snapshot.conversationId,8192)||snapshot.seedMid!==request.internetMessageId)throw Error('Conversa inválida ou de outra conta.');
 validateMessages(snapshot.messages);const ids=new Set();
 const messages=snapshot.messages.map(m=>{if(!text(m.entryId,8192)||ids.has(m.entryId)||typeof m.modified!=='string'||!Number.isFinite(Date.parse(m.modified)))throw Error('Identificação inválida na conversa.');ids.add(m.entryId);return {entryId:m.entryId,internetMessageId:m.internetMessageId,subject:m.subject,senderEmail:normalizeSender(m.senderEmail),modified:m.modified,body:m.internetMessageId===snapshot.seedMid?String(snapshot.contextBody||'').slice(0,3500):''};});
 if(!messages.some(m=>m.entryId===snapshot.seedId&&m.internetMessageId===snapshot.seedMid&&m.subject===request.subject))throw Error('O email inicial não consta da conversa.');
 if(!Array.isArray(snapshot.selectedIds)||snapshot.selectedIds.length<1||snapshot.selectedIds.length>100||new Set(snapshot.selectedIds).size!==snapshot.selectedIds.length||!snapshot.selectedIds.includes(snapshot.seedId)||snapshot.selectedIds.some(id=>!ids.has(id)))throw Error('Seleção inválida na conversa.');
 return {messages,conversationId:snapshot.conversationId,seedId:snapshot.seedId,seedMid:snapshot.seedMid,selectedIds:snapshot.selectedIds,visualSelected:snapshot.selectedIds.length,visualSelectionSupported:snapshot.visualSelectionSupported===true,contextBody:String(snapshot.contextBody||'').slice(0,3500),collectionMs:Math.max(0,Math.min(600000,Number(snapshot.collectionMs)||0))};
}
module.exports.validateSnapshot=validateSnapshot;
