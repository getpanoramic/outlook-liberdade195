'use strict';
const {normalizeSender}=require('./learning.cjs');
const {categorySuggest}=require('./classifier.cjs');
function validateMessages(messages){
 if(!Array.isArray(messages)||messages.length<2||messages.length>100)throw Error('Selecione entre 2 e 100 emails.');
 const ids=new Set();
 return messages.map(m=>{
  if(!m||typeof m.internetMessageId!=='string'||!m.internetMessageId||m.internetMessageId.length>2000||typeof m.subject!=='string'||m.subject.length>2000)throw Error('Um dos emails não tem identificação válida.');
  if(ids.has(m.internetMessageId))throw Error('A seleção contém cópias com o mesmo identificador. Arquive essas cópias individualmente.');ids.add(m.internetMessageId);
  return {internetMessageId:m.internetMessageId,subject:m.subject,senderEmail:normalizeSender(m.senderEmail)};
 });
}
function batchSuggestion(messages,folders,classify=null){
 const choices=messages.map(m=>classify?classify(m):categorySuggest({...m,body:typeof m.body==='string'?m.body.slice(0,3500):''},folders));
 const groups=new Map();for(const d of choices){const key=JSON.stringify([d.path,d.newName]);const group=groups.get(key)||{decision:d,count:0};group.count++;groups.set(key,group)}
 const ranked=[...groups.values()].sort((a,b)=>b.count-a.count);
 if(ranked.length===1)return {...ranked[0].decision,reason:'Os '+messages.length+' emails apontam para o mesmo destino. '+ranked[0].decision.reason,engine:'Seleção múltipla'};
 return {path:'Liberdade195',newName:'',reason:'Os emails apontam para pastas diferentes. Escolha uma única pasta para todos.',confidence:'baixa',engine:'Seleção múltipla',alternatives:[...new Set(ranked.map(g=>g.decision.path))].filter(p=>p!=='Liberdade195').slice(0,5)};
}
module.exports={validateMessages,batchSuggestion};
