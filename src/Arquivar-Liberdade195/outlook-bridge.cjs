'use strict';
const {spawn}=require('node:child_process'),crypto=require('node:crypto');
function createOutlookBridge({powershell,worker,runtime,cwd}){
 let current=null,tail=Promise.resolve();
 function start(){if(current&&!current.closed)return current;
  const child=spawn(powershell,['-NoLogo','-NoProfile','-NonInteractive','-STA','-File',worker,'-RuntimeDirectory',runtime],{cwd,windowsHide:true,stdio:['pipe','pipe','pipe']});
  const state={child,closed:false,pending:null,buffer:''};current=state;
  state.ready=new Promise((resolve,reject)=>{state.resolveReady=resolve;state.rejectReady=reject;});
  state.fail=error=>{if(state.closed)return;state.closed=true;clearTimeout(state.startTimer);state.rejectReady(error);if(state.pending){clearTimeout(state.pending.timer);state.pending.reject(error);state.pending=null;}if(current===state)current=null;};
  state.startTimer=setTimeout(()=>{state.fail(Error('O executor do Outlook demorou a iniciar.'));child.kill();},30000);
  child.stdout.setEncoding('utf8');child.stdout.on('data',data=>{state.buffer+=data;if(state.buffer.length>6e6){state.fail(Error('Resposta demasiado extensa.'));child.kill();return;}let index;while((index=state.buffer.indexOf('\n'))>=0){const line=state.buffer.slice(0,index).trim().replace(/^\uFEFF/,'');state.buffer=state.buffer.slice(index+1);if(!line)continue;let message;try{message=JSON.parse(line)}catch{state.fail(Error('Resposta inválida do executor do Outlook.'));child.kill();return;}if(message.ready===true){clearTimeout(state.startTimer);state.resolveReady();continue;}const pending=state.pending;if(!pending||message.id!==pending.id){state.fail(Error('Resposta fora de sequência do Outlook.'));child.kill();return;}clearTimeout(pending.timer);state.pending=null;pending.resolve({code:message.code,out:String(message.out||''),err:''});}});
  child.stderr.on('data',()=>{});child.on('error',e=>state.fail(e));child.on('close',()=>state.fail(Error('O executor do Outlook terminou. Verifique o resultado antes de repetir um movimento.')));child.stdin.on('error',e=>state.fail(e));return state;
 }
 async function execute(file,timeout){const state=start();await state.ready;if(state.closed)throw Error('O executor do Outlook não está disponível.');return new Promise((resolve,reject)=>{const id=crypto.randomUUID();const timer=setTimeout(()=>{state.fail(Error('A operação demorou demasiado. Verifique o Outlook antes de repetir.'));state.child.kill();},timeout);state.pending={id,resolve,reject,timer};try{state.child.stdin.write(JSON.stringify({id,file})+'\n',error=>{if(error)state.fail(Error('Não foi possível enviar o pedido ao Outlook. Verifique o resultado antes de repetir.'));});}catch{state.fail(Error('Não foi possível enviar o pedido ao Outlook. Verifique o resultado antes de repetir.'));}});}
 return {warm:()=>start().ready,request:(file,timeout=60000)=>{const result=tail.then(()=>execute(file,timeout));tail=result.catch(()=>{});return result;},close:()=>{if(current){const state=current;state.fail(Error('Executor local encerrado.'));state.child.stdin.end();state.child.kill();}}};
}
module.exports={createOutlookBridge};

