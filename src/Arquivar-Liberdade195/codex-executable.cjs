'use strict';
const fs=require('node:fs'),path=require('node:path');
const {execFile}=require('node:child_process');
let cached='',pending=null;
async function resolveCodex(configured){
 if(cached&&fs.existsSync(cached))return cached;
 if(configured&&fs.existsSync(configured))return configured;
 if(pending)return pending;
 pending=new Promise((resolve,reject)=>{
  const shell=path.join(process.env.SystemRoot||'C:\\Windows','System32','WindowsPowerShell','v1.0','powershell.exe');
  execFile(shell,['-NoProfile','-NonInteractive','-Command',"$ErrorActionPreference='Stop'; $p=Get-AppxPackage -Name OpenAI.Codex | Sort-Object Version -Descending | Select-Object -First 1; if(!$p){throw 'Codex não instalado'}; [Console]::Write((Join-Path $p.InstallLocation 'app/resources/codex.exe'))"],{windowsHide:true,timeout:15000,maxBuffer:16384},(err,out)=>{
   const candidate=(out||'').trim();
   if(err||!path.isAbsolute(candidate)||!fs.existsSync(candidate))return reject(Error('Não foi possível localizar o Codex instalado.'));
   cached=candidate;resolve(candidate);
  });
 }).finally(()=>{pending=null});
 return pending;
}
module.exports={resolveCodex};
