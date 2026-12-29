# O&M LPS/TOWERNEX

Hub de operación y mantenimiento LPS Grupo × TowerNex (Región Costa).
Página: https://krlos8586.github.io/-om-towernex/

## Módulos

- **Panel** y **Por tipo**: estado del contrato y trabajos del año escogido.
- **Sitios y trabajos** y **Mapa**: ficha por sitio, trabajos y enlaces a Sitetracker y al SharePoint de TowerNex.
- **Liquidación de correctivos / preventivos**: valores sin IVA, cobro de contratistas, gastos, actas y validación contra Sitetracker.
- **Seguimiento de obra**: hoja con avance, novedades y bitácora por job.
- **Cronogramas**: programación con Gantt, curva S y exportación a Excel, imagen y KMZ.
- **SharePoint TWN**, **Pendientes** y **Fuentes**.

El menú *Año* filtra todos los módulos. *Vista para reuniones* oculta valores según quién esté presente.

## Archivos

| Archivo | Contenido |
| --- | --- |
| `index.html` | Portada de acceso y la página completa, cifrada, con una copia de respaldo de los datos |
| `datos/registros.enc` | Liquidaciones, pendientes, notas, seguimiento y cronogramas (los guarda la página) |
| `datos/fuentes.enc` | Última lectura de Sitetracker y SharePoint (la guarda la página) |
| `datos/acceso.enc` | Acceso de guardado; no se edita a mano |
| `om-actualizador.user.js` | Actualizador para Chrome (Tampermonkey): lee Sitetracker y SharePoint con la sesión del usuario, solo lectura |
| `video/` | Escenas de la portada |

El contenido está cifrado (AES-GCM, clave derivada con PBKDF2-SHA256, 600 000 iteraciones). Solo se abre con correo y contraseña autorizados.
Las fuentes se leen al abrir la página si tienen más de una hora. La rama `archivo-2026` guarda el archivo de 2026.
