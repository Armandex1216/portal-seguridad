/* Barra flotante «← Atrás · Portal» que el portal añade a cada módulo.
   Aparece en la app instalada (no tiene botón de atrás) y cuando se entró desde el inicio del portal.
   No aparece a quien abre un módulo directo (p. ej. un trabajador que escanea el QR de un examen). */
(function () {
  if (window.top !== window || document.getElementById('portal-nav')) return;
  var app = matchMedia('(display-mode: standalone)').matches || navigator.standalone;
  var vino = false;
  try { vino = sessionStorage.getItem('portal-nav') === '1'; } catch (e) {}
  if (!app && !vino) return;

  function montar() {
    if (document.getElementById('portal-nav')) return;
    var host = document.createElement('div');
    host.id = 'portal-nav';
    host.style.cssText = 'position:fixed;left:14px;bottom:14px;z-index:2147483647';
    var s = host.attachShadow({ mode: 'open' });
    s.innerHTML =
      '<style>' +
      ':host{all:initial}' +
      '.b{display:flex;gap:2px;background:rgba(26,25,23,.92);border:1px solid rgba(232,201,127,.45);border-radius:999px;padding:4px;' +
      'box-shadow:0 10px 26px -10px rgba(0,0,0,.6);font:700 13px Montserrat,system-ui,-apple-system,"Segoe UI",sans-serif;backdrop-filter:blur(8px)}' +
      'button{all:unset;cursor:pointer;color:#fff;padding:8px 13px;border-radius:999px;display:flex;align-items:center;gap:6px;line-height:1;white-space:nowrap}' +
      'button:hover,button:focus-visible{background:rgba(232,201,127,.18);outline:none}' +
      'svg{flex:none}' +
      '.sep{width:1px;background:rgba(232,201,127,.3);margin:6px 0}' +
      '@media (max-width:480px){.t{display:none}button{padding:9px 11px}}' +
      '@media print{.b{display:none}}' +
      '</style>' +
      '<div class="b" role="navigation" aria-label="Navegación del portal">' +
      '<button id="at" title="Volver a la pantalla anterior" aria-label="Atrás">' +
      '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#e8c97f" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><path d="M15 18l-6-6 6-6"/></svg><span class="t">Atrás</span></button>' +
      '<span class="sep"></span>' +
      '<button id="in" title="Ir al inicio del portal" aria-label="Portal">' +
      '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#e8c97f" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M3 11l9-7 9 7"/><path d="M5 10v10h14V10"/></svg><span class="t">Portal</span></button>' +
      '</div>';
    s.getElementById('at').onclick = function () {
      var dentro = false;
      try { dentro = document.referrer && new URL(document.referrer).origin === location.origin; } catch (e) {}
      if (history.length > 1 && (dentro || app)) history.back();
      else location.href = '/';
    };
    s.getElementById('in').onclick = function () { location.href = '/'; };
    // Se esconde en pantalla completa (presentaciones) y al imprimir
    document.addEventListener('fullscreenchange', function () {
      host.style.display = document.fullscreenElement ? 'none' : '';
    });
    document.body.appendChild(host);
  }
  if (document.body) montar(); else document.addEventListener('DOMContentLoaded', montar);
})();
