const normalize=s=>String(s).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
const subjectText=s=>normalize(String(s||'').replace(/^(?:\s*(?:re|fw|fwd|res|enc|tr)\s*:\s*)+/i,''));
function references(text){return [...String(text).matchAll(/\b(ESC|PAP|PAS|PIE)\s*[-_ ]*0*(\d{1,4})(?=$|[^a-z0-9])/gi)].map(m=>({kind:m[1].toUpperCase(),n:Number(m[2])}));}
function localSuggest(mail,folders){
 const subject=subjectText(mail.subject),text=subject+' '+normalize(mail.body.slice(0,3000));
 const refs=references(mail.subject);const ref=refs.length===1?refs[0]:null;
 if(ref){
  const base='Liberdade195/'+ref.kind;const candidates=folders.filter(f=>f.path.startsWith(base+'/'));
  let found=candidates.filter(f=>{const r=references(f.name);return r.some(x=>x.kind===ref.kind&&x.n===ref.n)||(/^\d+$/.test(f.name)&&Number(f.name)===ref.n)});
  if(found.length===1)return {path:found[0].path,newName:'',reason:'Referência '+ref.kind+String(ref.n).padStart(3,'0')+' identificada no assunto.',confidence:'alta'};
  let parent=base;
  const discipline=/\bavac\b/.test(subject)?'AVAC':/\b(ie|knx|bus|eletric|electr)/.test(subject)?'IE':/\b(aguas|esgotos|hidraulic)/.test(subject)?'RE':null;
  if(discipline&&folders.some(f=>f.path===base+'/Especialidades/'+discipline))parent=base+'/Especialidades/'+discipline;
  else if(ref.kind==='ESC'&&folders.some(f=>f.path===base+'/Civil'))parent=base+'/Civil';
  const disambiguated=found.filter(f=>f.path.startsWith(parent+'/'));if(disambiguated.length===1)return {path:disambiguated[0].path,newName:'',reason:'Referência e especialidade identificadas no assunto.',confidence:'alta'};
  if(folders.some(f=>f.path===parent))return {path:parent,newName:(parent===base?ref.kind:'')+String(ref.n).padStart(3,'0'),reason:'A referência '+ref.kind+ref.n+' não tem uma pasta inequívoca. Confirmar a criação e a especialidade.',confidence:'média'};
 }
 const rules=[[/balizamento|planeamento/,'Planeamento%2Fbalizamentos'],[/ata.*especialidade/,'Atas/Atas Especialidades'],[/\bbim\b/,'Atas/BIM'],[/\bata\b/,'Atas'],[/monitoriza/,'Monitorização'],[/elevador/,'Elevadores'],[/amianto/,'Ambiente/ESG/Amianto'],[/escoramento/,'Escoramentos'],[/nao conformidade|\bnc\s*\d/,'NCs'],[/fachada|inasus|caixilharia/,'Fachadas'],[/ensaio.*beta/,'Ensaios Betão'],[/licenciamento/,'Licenciamentos']];
 for(const [re,suffix] of rules){if(re.test(text)){const f=folders.find(f=>normalize(f.path)==='liberdade195/'+normalize(suffix));if(f)return {path:f.path,newName:'',reason:'Sugestão local por assunto e conteúdo; confirme o destino.',confidence:'média'};}}
 return {path:'Liberdade195',newName:'',reason:'Sem correspondência suficientemente clara. Escolha a subpasta antes de mover.',confidence:'baixa'};
}
function validateDecision(d,folders){
 if(!d||typeof d.path!=='string'||!folders.some(f=>f.path===d.path))throw Error('O destino sugerido não existe em Liberdade195.');
 if(typeof d.newName!=='string'||d.newName.length>100||/[\\/\x00-\x1f]/.test(d.newName)||d.newName!==d.newName.trim()||['.','..'].includes(d.newName))throw Error('Nome de nova pasta inválido.');
 if(typeof d.reason!=='string'||!['alta','média','baixa'].includes(d.confidence))throw Error('Sugestão inválida.');
 return d;
}
function fastSuggest(mail,folders){
 const refs=[...new Map(references(mail.subject).map(r=>[r.kind+':'+r.n,r])).values()];
 if(refs.length!==1)return null;
 const ref=refs[0],subject=subjectText(mail.subject),base='Liberdade195/'+ref.kind;
 const overlappingRange=folders.some(f=>{if(!f.path.startsWith(base+'/'))return false;const r=references(f.name).filter(x=>x.kind===ref.kind);return r.length>1&&ref.n>=Math.min(...r.map(x=>x.n))&&ref.n<=Math.max(...r.map(x=>x.n))});
 if(overlappingRange)return null;
 const candidates=folders.filter(f=>f.path.startsWith(base+'/')).filter(f=>
  (/^\d+$/.test(f.name)&&Number(f.name)===ref.n)||
  new RegExp('^'+ref.kind+'[ _-]*0*'+ref.n+'$','i').test(f.name)
 );
 const disciplines=[];
 for(const [name,re] of [['AVAC',/\bavac\b/],['IE',/\bie\b|\bknx\b|\bbus\b|eletric|electr|ilumin/],['RE',/\bre\b|esgoto|hidraulic|\baguas\b/],['SCIE',/\bscie\b|sprinkler/]]){if(re.test(subject))disciplines.push(name)}
 if(disciplines.length>1)return null;
 const specialty=/eletric|electr|knx|\bbus\b|avac|scie|sprink|hidraulic|ilumin|quadro|bomba|ventila|climatiz|tubage|valvula|\baguas\b|esgoto/;
 const civil=/paviment|pintur|\bporta\b|revest|caixilh|betao|resina|impermeab|\bvidro/;
 const matching=disciplines.length?candidates.filter(f=>f.path.startsWith(base+'/Especialidades/'+disciplines[0]+'/')):(civil.test(subject)&&!specialty.test(subject)?candidates.filter(f=>!f.path.startsWith(base+'/Especialidades/')):candidates);
 if(matching.length===1)return {path:matching[0].path,newName:'',reason:'Referência '+ref.kind+String(ref.n).padStart(3,'0')+' identificada no assunto'+(disciplines.length?' e especialidade '+disciplines[0]:'')+'.',confidence:'alta',engine:'Referência identificada'};
 if(disciplines.length===1&&matching.length===0){
  const parent=base+'/Especialidades/'+disciplines[0];
  if(folders.some(f=>f.path===parent))return {path:parent,newName:String(ref.n).padStart(3,'0'),reason:'O assunto identifica '+ref.kind+String(ref.n).padStart(3,'0')+' e a especialidade '+disciplines[0]+'. Proponho criar a subpasta neste ramo.',confidence:'alta',engine:'Referência e especialidade identificadas'};
 }
 if(ref.kind==='PAP'&&matching.length===0&&disciplines.length===0&&!specialty.test(subject)&&civil.test(subject)&&folders.some(f=>f.path===base)){
  // Range folders need human/AI interpretation (for example PAP003 a PAP006).
  return {path:base,newName:'PAP'+String(ref.n).padStart(3,'0'),reason:'O assunto identifica o PAP'+String(ref.n).padStart(3,'0')+' de construção civil. Proponho criar a pasta para esta referência.',confidence:'alta',engine:'Referência identificada'};
 }
 return null;
}
function compactFolders(mail,folders){
 const refs=[...new Map(references(mail.subject).map(r=>[r.kind+':'+r.n,r])).values()];if(refs.length!==1)return folders;
 const ref=refs[0];
 return folders.filter(f=>{
  // Keep every parent branch and every descriptive/range folder. Only discard
  // unrelated numbered leaves; the complete tree remains in the confirmation UI.
  if(folders.some(child=>child.path.startsWith(f.path+'/')))return true;
  if(/^\d+$/.test(f.name))return Number(f.name)===ref.n;
  if(/^(ESC|PAP|PAS|PIE)[ _-]*\d+$/i.test(f.name))return references(f.name).some(r=>r.kind===ref.kind&&r.n===ref.n);
  return true;
 });
}
function categorySuggest(mail,folders){
 const exact=fastSuggest(mail,folders);if(exact)return exact;
 const refs=[...new Map(references(mail.subject).map(r=>[r.kind+':'+r.n,r])).values()];
 if(refs.length===1){
  const ref=refs[0],base='Liberdade195/'+ref.kind;
  const matches=folders.filter(f=>f.path.startsWith(base+'/')).filter(f=>{
   if(/^\d+$/.test(f.name))return Number(f.name)===ref.n;
   const rs=references(f.name).filter(r=>r.kind===ref.kind);
   return rs.some(r=>r.n===ref.n)||(rs.length>1&&ref.n>=Math.min(...rs.map(r=>r.n))&&ref.n<=Math.max(...rs.map(r=>r.n)));
  });
  if(matches.length>1)return {path:base,newName:'',reason:'Esta referência existe em várias subpastas. Confirme a especialidade ou peça uma análise com IA.',confidence:'baixa',engine:'Sugestão imediata',alternatives:matches.slice(0,5).map(f=>f.path)};
  const local=localSuggest(mail,folders);
  return {...local,confidence:matches.length===1?'média':local.confidence,engine:'Sugestão imediata',reason:local.reason+' Confirme o ramo da referência.'};
 }
 const subject=subjectText(mail.subject);
 const opening=normalize(String(mail.body||'').split(/\r?\n\s*(?:from:|de:|sent:|enviado:|_{5,}|-{5,})/i)[0].split(/cumprimentos|kind regards|best regards/i)[0].slice(0,3500));
 const rules=[
  ['Planeamento/balizamentos',/balizamento|planeamento|cronograma|caminho critico/],
  ['Monitorização',/monitoriza|leitura.*alvo|alvo.*leitura|inclinometro|piezometro/],
  ['Atas/Atas Especialidades',/ata.{0,30}especialidade|reuniao.{0,30}especialidade/],
  ['Atas',/\bata\b|\batas\b/], ['BIM',/\bbim\b|\bifc\b|navisworks/],
  ['Económico',/auto de medi|autos de medi|controlo orcamental|orcamento|fatura|factura|pagamento|trabalhos.{0,15}(mais|menos)|adicionais|menor valia|proposta.{0,15}(preco|comercial)/],
  ['Económico/PTC',/\bptc\b/], ['Económico/OAs',/\boa\s*\d|ordem.{0,5}altera/],
  ['Elevadores',/elevador|elevadores|schindler|thyssenkrupp|\botis\b/],
  ['Ensaios Betão',/ensaio.{0,30}betao|betao.{0,30}ensaio|provete|esclerometro/],
  ['Escoramentos',/escoramento|escoramentos|reescoramento/],
  ['Ambiente/ESG/Amianto',/amianto|asbestos/], ['Ambiente/ESG',/residuos|\bmirr\b|\begar\b|ambiental|sustentabilidade|\besg\b/],
  ['Segurança/Acidentes/Incidentes',/acidente|incidente|quase acidente/],
  ['Segurança/PEPs',/\bpep\b|\bpeps\b|plano especifico.{0,10}prevencao/],
  ['Segurança',/\bsst\b|seguranca.{0,15}trabalho|prevencao.{0,15}risco|comunicacao previa/],
  ['NCs',/nao conformidade|\bnc\s*\d/], ['SCIE',/\bscie\b|incendio|sprinkler/],
  ['Especialidades/Instalações/AVAC',/\bavac\b|ventilacao|climatizacao|climatizador/],
  ['Especialidades/Instalações/IE',/\bknx\b|\bbus\b|eletric|electr|iluminacao/],
  ['Especialidades/Instalações',/instalacoes.{0,10}especiais|hidraulic|aguas|esgotos|tubagen|valvula/],
  ['Fachadas',/fachada|inasus|caixilharia|caixilharias|muro cortina|\bve\s*\d/],
  ['Levantamentos',/levantamento|topograf/], ['Licenciamentos',/licenciamento|licenca|\bcml\b|camara municipal|\bovp\b|ocupacao.{0,15}via.{0,10}publica/],
  ['Lojas',/\bloja\b|\blojas\b|fit.?out/], ['Preparações',/preparacao|preparacoes|desenho.{0,15}fabrico|serralharia|metalica/],
  ['Projetos',/revisao.{0,15}projeto|alteracao.{0,15}projeto|memoria descritiva/],
  ['Relatórios',/relatorio mensal|relatorio semanal/], ['Alternativas',/solucao alternativa|acabamento alternativo/],
  ['Otimizações/Variantes Projeto',/otimizacao|variante|value engineering/], ['Imprevistos',/imprevisto/]
 ];
 const decode=s=>normalize(s.replace(/%2f/ig,'/'));
 const scores=new Map();
 for(const [suffix,re] of rules){
  let score=re.test(subject)?12:re.test(opening)?4:0;if(!score)continue;
  const target='liberdade195/'+decode(suffix);
  let folder=folders.find(f=>decode(f.path)===target);
  if(!folder){const parent=target.slice(0,target.lastIndexOf('/'));folder=folders.find(f=>decode(f.path)===parent)}
  if(!folder||folder.path==='Liberdade195')continue;
  score+=suffix.split('/').length*.6;scores.set(folder.path,Math.max(scores.get(folder.path)||0,score));
 }
 // Descriptive folder names provide extra evidence, without interpreting a bare
 // number or a person's signature as a category.
 for(const f of folders){
  if(f.path==='Liberdade195'||references(f.name).length||/^\d+$/.test(f.name))continue;
  const words=decode(f.name).match(/[a-z0-9]{4,}/g)||[];
  const hits=words.filter(w=>!['liberdade','especialidades','instalacoes','projeto','assuntos','documentacao','info','informacao','documento','documentos'].includes(w)&&new RegExp('\\b'+w+'\\b').test(subject));
  if(hits.length)scores.set(f.path,Math.max(scores.get(f.path)||0,hits.length*6));
 }
 const ranked=[...scores].sort((a,b)=>b[1]-a[1]);
 if(!ranked.length)return {path:'Liberdade195',newName:'',reason:'Não há uma correspondência clara. Escolha uma subpasta ou peça a análise com IA.',confidence:'baixa',engine:'Sugestão imediata'};
 const [best,score]=ranked[0],runner=ranked.find(([p])=>p!==best&&!p.startsWith(best+'/')&&!best.startsWith(p+'/'));
 const ambiguous=runner&&score-runner[1]<3;
 return {path:best,newName:'',reason:ambiguous?'Há mais de um tema possível. Confirme o destino ou peça a análise com IA.':'O assunto e o conteúdo correspondem ao tema desta pasta.',confidence:ambiguous?'baixa':score>=12?'alta':'média',engine:'Sugestão imediata',alternatives:ranked.slice(1,4).map(([p])=>p)};
}
module.exports={references,localSuggest,validateDecision,fastSuggest,compactFolders,categorySuggest};
