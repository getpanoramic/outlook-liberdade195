'use strict';
const fs=require('node:fs'),crypto=require('node:crypto');
function atomicJson(file,value){const temporary=file+'.'+crypto.randomUUID()+'.tmp';fs.writeFileSync(temporary,JSON.stringify(value));try{for(let attempt=0;;attempt++){try{fs.renameSync(temporary,file);return;}catch(e){if(!['EPERM','EACCES','EBUSY'].includes(e.code)||attempt>=5)throw e;Atomics.wait(new Int32Array(new SharedArrayBuffer(4)),0,0,20*(attempt+1));}}}finally{try{fs.rmSync(temporary,{force:true})}catch{}}}
module.exports={atomicJson};
