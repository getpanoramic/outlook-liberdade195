'use strict';
const fs=require('node:fs'),path=require('node:path'),crypto=require('node:crypto');
const {atomicJson}=require('./atomic-json.cjs');
function createHistory(runtime){
 const session=crypto.randomUUID();
 const directory=path.join(runtime,'history');fs.mkdirSync(directory,{recursive:true});
 const idOk=id=>typeof id==='string'&&/^[a-f0-9-]{36}$/i.test(id);
 function files(id){if(!idOk(id))throw Error('Histórico inválido.');return {meta:path.join(directory,id+'.json'),journal:path.join(runtime,id+'.journal.jsonl')};}
 function save(meta){const file=files(meta.id).meta;atomicJson(file,meta);}
 function begin(account,destination,count){const id=crypto.randomUUID(),meta={id,account,destination,count,time:new Date().toISOString(),status:'running',session};save(meta);fs.writeFileSync(files(id).journal,'');return {...meta,journalFile:files(id).journal};}
 function load(id,account){const meta=JSON.parse(fs.readFileSync(files(id).meta,'utf8'));if(meta.account.toLowerCase()!==account.toLowerCase())throw Error('Histórico de outra conta.');let events=[],corrupt=false;try{events=fs.readFileSync(files(id).journal,'utf8').trim().split(/\r?\n/).filter(Boolean).flatMap(line=>{try{return [JSON.parse(line)]}catch{corrupt=true;return []}})}catch{}const moved=new Map(),undone=new Set();for(const e of events){if(e.kind==='moved'&&e.entryId&&e.sourceId&&e.mid)moved.set(e.entryId,e);if(e.kind==='undone')undone.add(e.entryId);}const records=[...moved.values()].filter(e=>!undone.has(e.entryId));if(meta.status==='running'&&meta.session!==session)meta.status='interrupted';const incomplete=corrupt||events.some(e=>e.kind==='untracked');return {...meta,records,incomplete,moved:Math.max(moved.size,meta.reportedMoved||0),undone:undone.size,canUndo:records.length>0&&meta.status!=='running'&&!incomplete};}
 function finish(id,account,result,error){const meta=JSON.parse(fs.readFileSync(files(id).meta,'utf8'));if(meta.account!==account)throw Error('Histórico de outra conta.');if(result?.moved!=null)meta.reportedMoved=result.moved;else if(result?.ok===true&&result?.restored==null&&result?.batch!==true)meta.reportedMoved=result.alreadyThere?0:1;meta.status=error?'interrupted':result?.failed>0?'partial':'finished';meta.error=error?String(error).slice(0,400):'';meta.completed=new Date().toISOString();if(result?.timings){if(result.restored!=null)meta.undoTimings=result.timings;else meta.timings=result.timings;}const recovery=result?.batch?result.results?.map(r=>r.undo).filter(Boolean):result?.undo?[result.undo]:result?.results?.map(r=>r.undo).filter(Boolean)||[];for(const e of recovery||[])if(e.journalWarning)fs.appendFileSync(files(id).journal,JSON.stringify(e)+'\n');save(meta);return load(id,account);}
 function list(account){return fs.readdirSync(directory).filter(n=>/^[a-f0-9-]{36}\.json$/i.test(n)).flatMap(name=>{try{const h=load(name.slice(0,-5),account);return [{id:h.id,time:h.time,destination:h.destination,count:h.count,moved:h.moved,undone:h.undone,canUndo:h.canUndo,status:h.incomplete?'incomplete':h.status}]}catch{return []}}).sort((a,b)=>b.time.localeCompare(a.time)).slice(0,100);}
 return {begin,finish,load,list,journalFile:id=>files(id).journal};
}
module.exports={createHistory};

