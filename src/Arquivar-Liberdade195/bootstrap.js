(function () {
  'use strict';
  var token = document.querySelector('meta[name="lib195-token"]').content;
  window.lib195Report = function (kind, message, source) {
    try {
      var xhr = new XMLHttpRequest();
      xhr.open('POST', '/api/diagnostics', true);
      xhr.setRequestHeader('Content-Type', 'application/json');
      xhr.setRequestHeader('X-Lib195-Token', token);
      xhr.send(JSON.stringify({ kind: kind, message: String(message || '').slice(0, 700), source: String(source || '').split('?')[0].slice(0, 300) }));
    } catch (_) {}
  };
  window.addEventListener('error', function (event) {
    var script = event.target && event.target.src;
    window.lib195Report('error', event.message || 'Falha ao carregar recurso', script || event.filename);
    var el = document.getElementById('status');
    if (el && !window.lib195Started) {
      el.textContent = 'Falha ao iniciar o suplemento: ' + (event.message || 'não foi possível carregar a biblioteca do Outlook.');
      el.className = 'error';
    }
  }, true);
  window.addEventListener('securitypolicyviolation', function (event) {
    window.lib195Report('csp', event.effectiveDirective, event.blockedURI);
  });
  window.addEventListener('unhandledrejection', function (event) {
    window.lib195Report('promise', event.reason && event.reason.message || 'Falha numa operação assíncrona');
  });
  window.lib195Report('boot', 'Bootstrap carregado');
  window.setTimeout(function () {
    if (!window.lib195Started) {
      var el = document.getElementById('status');
      if (el) { el.textContent = 'O Outlook não concluiu a ligação ao suplemento. Feche este painel e volte a abri-lo. Se persistir, o diagnóstico local permite identificar a causa.'; el.className = 'error'; }
      window.lib195Report('timeout', 'Arranque não concluído em 25 segundos');
    }
  }, 25000);
}());
