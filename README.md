# Dashboard curso IA generativa para entornos laborales

Panel de seguimiento del curso SENCE de Empoderatech. La página (`index.html`) se publica en GitHub Pages y lee los datos desde un Apps Script que consulta la planilla de participantes.

Solo muestra totales: no incluye nombres, correos ni RUT.

## Archivos

- `index.html`: la página del dashboard.
- `logo.png`: logo e-tech del encabezado.
- `apps-script/Code.gs`: código que va en Apps Script (lee la planilla y entrega los datos).

## Cómo se arma

1. Apps Script: pega `apps-script/Code.gs`, reemplaza `PEGA_AQUI_EL_ID_DE_TU_PLANILLA` por el ID de la planilla e implementa como aplicación web (ejecutar como "Yo", acceso "Cualquier persona"). Copia la URL que termina en `/exec`.
2. Página: en `index.html`, pega esa URL en `URL_DATOS`.
3. GitHub Pages: Settings > Pages > Deploy from a branch > `main` > carpeta `/ (root)`.

## Cambios frecuentes

- Colores: bloque `:root` al inicio del CSS de `index.html`.
- Módulos que se muestran: `MODULOS_A_MOSTRAR` en `Code.gs`.
- Si cambias `Code.gs` en Apps Script, crea una nueva versión de la implementación (Implementar > Administrar implementaciones > editar > Nueva versión). La URL no cambia.

## Privacidad

El repositorio y la página son públicos, y la URL de Apps Script queda accesible para cualquiera que la conozca. Eso expone los totales del curso (participantes, asistencia, conexiones, entregas). El ID de la planilla no se sube al repositorio.
