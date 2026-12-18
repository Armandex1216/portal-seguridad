/* Routing Middleware del portal.
   Solo actúa cuando se abre una PÁGINA de un módulo (navegación del navegador):
   trae la página del módulo y le añade <script src="/portal-nav.js">, que dibuja
   la barra flotante «← Atrás · Portal». Todo lo demás (JS, CSS, imágenes, API)
   sigue por los rewrites de vercel.json sin pasar por aquí. */

const MODULOS = {
  presentaciones: 'https://diapositivas-seguridad.vercel.app',
  evaluaciones: 'https://examenes-seguridad-industrial.vercel.app',
  informes: 'https://informes-seguridad.vercel.app',
  cumplimiento: 'https://qr-cumplimiento-de-obligaciones.vercel.app',
};

export const config = {
  matcher: ['/presentaciones/:path*', '/evaluaciones/:path*', '/informes/:path*', '/cumplimiento/:path*'],
};

const TAG = '<script src="/portal-nav.js" defer></script>';

export default async function middleware(request) {
  if (request.method !== 'GET') return;
  const dest = request.headers.get('sec-fetch-dest');
  const accept = request.headers.get('accept') || '';
  const esPagina = dest ? dest === 'document' : accept.includes('text/html');
  if (!esPagina) return; // sigue con los rewrites normales

  const url = new URL(request.url);
  const m = url.pathname.match(/^\/(presentaciones|evaluaciones|informes|cumplimiento)(\/.*)?$/);
  if (!m || !m[2]) return; // "/modulo" sin barra: lo maneja el redirect de vercel.json
  const origen = MODULOS[m[1]];
  const prefijo = '/' + m[1];

  let r;
  try {
    const h = new Headers();
    for (const k of ['accept', 'accept-language', 'cookie', 'user-agent', 'if-none-match', 'if-modified-since']) {
      const v = request.headers.get(k);
      if (v) h.set(k, v);
    }
    r = await fetch(origen + m[2] + url.search, { headers: h, redirect: 'manual' });
  } catch {
    return; // si falla, que lo intente el rewrite normal
  }

  const headers = new Headers(r.headers);
  // Redirecciones del módulo: devolverlas bajo el dominio del portal
  const loc = headers.get('location');
  if (loc && loc.startsWith(origen)) headers.set('location', prefijo + loc.slice(origen.length));

  const tipo = headers.get('content-type') || '';
  if (r.status !== 200 || !tipo.includes('text/html')) {
    return new Response(r.body, { status: r.status, headers });
  }

  let html = await r.text();
  if (!html.includes('/portal-nav.js')) {
    html = /<\/head>/i.test(html) ? html.replace(/<\/head>/i, TAG + '</head>')
         : /<\/body>/i.test(html) ? html.replace(/<\/body>/i, TAG + '</body>')
         : html + TAG;
  }
  headers.delete('content-length');
  headers.delete('content-encoding');
  headers.delete('etag');
  headers.set('cache-control', 'no-cache');
  return new Response(html, { status: 200, headers });
}
