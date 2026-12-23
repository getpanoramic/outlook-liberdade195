'use strict';
const {categorySuggest,references}=require('./classifier.cjs');
function createRecommender(learning,examples){
 function recommend(account,mail,folders){const remembered=learning.suggest(account,mail,folders),classified=categorySuggest(mail,folders),sender=learning.suggestSender(account,mail,folders),ranked=examples.rank(account,mail,folders);let chosen;
 if(remembered&&['manual','legacy'].includes(remembered.provenance))chosen=remembered;
 else if(references(mail.subject).length)chosen=remembered&&remembered.provenance==='ai'?remembered:classified;
 else if(remembered&&remembered.provenance==='ai')chosen=remembered;
 else if(sender)chosen=sender;
 else if(ranked[0]&&ranked[0].confidence!=='baixa'&&((ranked[0].exact&&(!ranked[1]||!ranked[1].exact))||(ranked[0].score>=.78&&(!ranked[1]||ranked[0].score-ranked[1].score>=.18))))chosen=ranked[0];
 else chosen=remembered||classified;
 const candidates=[chosen,...ranked,remembered,sender,classified,...(classified.alternatives||[]).map(path=>({path,newName:'',confidence:'baixa',reason:'Outro destino temático possível; confirme antes de mover.'}))].filter(Boolean),options=[],seen=new Set();for(const c of candidates){if(!folders.some(f=>f.path===c.path))continue;const id=c.path+'\0'+(c.newName||'');if(seen.has(id))continue;seen.add(id);options.push({path:c.path,newName:c.newName||'',confidence:c.confidence||'baixa',reason:c.reason||'Alternativa',engine:c.engine||'Alternativa'});if(options.length===3)break;}return {...chosen,alternatives:options.slice(1).map(x=>x.path),options};
 }
 function batch(account,messages,folders){const {batchSuggestion}=require('./batch.cjs');const choices=messages.map(m=>recommend(account,m,folders));let at=0;const chosen=batchSuggestion(messages,folders,()=>choices[at++]);const candidates=[chosen,...choices.flatMap(c=>c.options||[c])],seen=new Set(),options=[];for(const c of candidates){const id=c.path+'\0'+(c.newName||'');if(seen.has(id))continue;seen.add(id);options.push({path:c.path,newName:c.newName||'',confidence:c.confidence,reason:c===chosen?c.reason:'Alternativa para parte da seleção: '+c.reason,engine:c.engine});if(options.length===3)break;}return {...chosen,options};}
 return {recommend,batch};
}
module.exports={createRecommender};
