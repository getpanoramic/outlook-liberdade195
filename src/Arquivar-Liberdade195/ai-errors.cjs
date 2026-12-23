'use strict';
function describeAIError(error){
 const text=String(error?.message||'')+' '+String(error?.diagnostic||'');
 let code='AI_UNAVAILABLE',reason='O Codex não conseguiu concluir a análise.',action='Volte a tentar. Se persistir, abra a app Codex e confirme que funciona.';
 if(/localizar o Codex|ENOENT|not installed/i.test(text)){code='AI_NOT_FOUND';reason='Não foi encontrada uma instalação utilizável do Codex.';action='Abra ou atualize a app Codex e volte a tentar.';}
 else if(/401|unauthorized|authentication|not logged|sign in|token.*expired/i.test(text)){code='AI_AUTH';reason='A sessão do Codex precisa de autenticação.';action='Abra a app Codex, confirme o início de sessão e volte a tentar.';}
 else if(/429|quota|rate.limit|usage.limit/i.test(text)){code='AI_LIMIT';reason='O serviço de IA atingiu um limite de utilização.';action='Aguarde e volte a tentar; confirme também os limites da sua conta Codex.';}
 else if(/demorou|timeout|timed out/i.test(text)){code='AI_TIMEOUT';reason='A IA não respondeu dentro do tempo disponível.';action='Volte a tentar dentro de alguns instantes.';}
 else if(/ENOTFOUND|ECONN|network|connection|dns|tls|certificate/i.test(text)){code='AI_CONNECTION';reason='Não foi possível estabelecer ligação ao serviço de IA.';action='Verifique a ligação à Internet e volte a tentar.';}
 else if(/unexpected argument|unknown.*(flag|feature)|unrecognized|unsupported.*(option|feature)/i.test(text)){code='AI_COMPATIBILITY';reason='A versão atual do Codex não reconheceu uma opção do suplemento.';action='O suplemento precisa de uma atualização de compatibilidade.';}
 else if(error instanceof SyntaxError||/invalid.*(json|schema)|JSON|destino inválido|pasta inválida/i.test(text)){code='AI_RESPONSE';reason='A resposta da IA não pôde ser validada como um destino seguro.';action='Volte a tentar ou escolha a pasta manualmente.';}
 return {code,reason,action,message:reason+'\n\n'+action+'\n\nO destino anterior foi mantido. Nenhum email foi movido.\nCódigo: '+code};
}
module.exports={describeAIError};
