# Portal de Seguridad Industrial · U.M. Pallancata – Selene

Un solo sitio, sin usuario ni contraseña, con los módulos de Seguridad Industrial:

| Ruta | Módulo | Repo de origen | Despliegue original |
|---|---|---|---|
| `/` | Inicio del portal | este repo | — |
| `/presentaciones/` | Diapositivas de Seguridad | `DIAPOSITIVAS-SEGURIDAD-` | diapositivas-seguridad.vercel.app |
| `/evaluaciones/` | Evaluación de Inducción Específica (rendir examen) | `Examenes-Seguridad-Industrial` | examenes-seguridad-industrial.vercel.app |
| `/evaluaciones/admin` | Panel del evaluador | `Examenes-Seguridad-Industrial` | examenes-seguridad-industrial.vercel.app/admin |
| `/informes/` | Informes de Seguridad (semanal, mensual, anexos MEM, CPI) | `Informes-Seguridad` | https://informes-seguridad.vercel.app |

## Cómo funciona
Cada módulo sigue en su propio repo y su propio proyecto de Vercel. Este portal usa **rewrites** de Vercel (`vercel.json`) para mostrarlos bajo el mismo dominio. Al subir cambios a un módulo, el portal muestra la versión nueva sin tocar nada aquí.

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

## Módulo Informes
Igual que los otros módulos, `/informes/` es un rewrite al despliegue de Vercel del repo `Informes-Seguridad`. Los cambios se hacen solo en ese repo: cada push a su `main` se ve en el portal sin tocar nada aquí.
