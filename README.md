# Portal de Seguridad Industrial · U.M. Pallancata – Selene

Un solo sitio, sin usuario ni contraseña, con los módulos de Seguridad Industrial:

| Ruta | Módulo | Repo de origen | Despliegue original |
|---|---|---|---|
| `/` | Inicio del portal | este repo | — |
| `/presentaciones/` | Diapositivas de Seguridad | `DIAPOSITIVAS-SEGURIDAD-` | diapositivas-seguridad.vercel.app |
| `/evaluaciones/` | Evaluación de Inducción Específica (rendir examen) | `Examenes-Seguridad-Industrial` | examenes-seguridad-industrial.vercel.app |
| `/evaluaciones/admin` | Panel del evaluador | `Examenes-Seguridad-Industrial` | examenes-seguridad-industrial.vercel.app/admin |
| `/informes/` | Informes de Seguridad (semanal, mensual, historial) | `Informes-Seguridad` | informes-seguridad.vercel.app |
| `/cumplimiento/` | Cumplimiento DS 024 (QR) · app de campo (**en desarrollo**) | `QR-cumplimiento-de-obligaciones` | qr-cumplimiento-de-obligaciones.vercel.app |
| `/cumplimiento/monitoreo.html` | Monitoreo DS 024 (misma cuenta que el Panel de evaluaciones) | `QR-cumplimiento-de-obligaciones` | qr-cumplimiento-de-obligaciones.vercel.app/monitoreo.html |

## Cómo funciona
Cada módulo sigue en su propio repo y su propio proyecto de Vercel. Este portal usa **rewrites** de Vercel (`vercel.json`) para mostrarlos bajo el mismo dominio. Al subir cambios a un módulo, el portal muestra la versión nueva sin tocar nada aquí.

## Botón «← Atrás · Portal» dentro de los módulos
La app instalada no tiene botón de atrás del navegador. `middleware.js` añade `<script src="/portal-nav.js">` a cada página de un módulo, y ese script dibuja una barra flotante abajo a la izquierda con **Atrás** (pantalla anterior) y **Portal** (inicio). Aparece en la app instalada o cuando se entró desde el inicio del portal; no aparece a quien abre un módulo directo (QR de examen). Al agregar un módulo nuevo, añadirlo también a `MODULOS` y `matcher` en `middleware.js`.

## Desplegar
1. Vercel → **Add New → Project** → importar `portal-seguridad`.
2. Framework: **Other**. Sin comando de build. Directorio raíz: `/`.
3. Deploy. (Opcional: asignar un dominio propio en Settings → Domains).

## Acceso directo en el escritorio
El portal es instalable (PWA). En Chrome/Edge: botón **«Instalar en el escritorio»** del inicio, o menú ⋮ → Transmitir, guardar y compartir → Instalar página como app. Clic derecho sobre el ícono instalado muestra accesos rápidos a Presentaciones y Panel de evaluaciones.

## Agregar un módulo nuevo
1. Desplegar el módulo en su propio proyecto de Vercel (con rutas relativas).
2. En `vercel.json` agregar un redirect `/nuevo` → `/nuevo/` y dos rewrites `/nuevo/` y `/nuevo/:path*` hacia su dominio.
3. En `index.html` reemplazar la tarjeta «Próximamente» por la del nuevo módulo.
