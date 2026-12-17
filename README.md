# Tablero de incentivos · Perú TT

Página: `https://<tu-usuario>.github.io/visuales-sales-1/incentivos/`

## Qué hay aquí
- `incentivos/index.html` – el tablero (filtros, totales, rutas, mesas, supervisores).
- `incentivos/data/` – lo que publica la macro: `incentivo_rl.csv`, `incentivo_mesa.csv`, `meta.json`.
- `PublicarTablero.bas` – macro para importar en el motor (Excel).
- `.gitignore` – evita que el motor (.xlsx/.xlsm) se suba a GitHub.

## Actualizar el tablero
1. Pega la data nueva en el motor y revisa la hoja **Control**.
2. Corre la macro **PublicarTablero** (botón o Alt+F8).
3. En 1 o 2 minutos la página muestra los datos nuevos (recarga con Ctrl+F5).

## Ojo con la data
Lo que está en `incentivos/data/` lo puede descargar cualquiera que vea la página.
Con una cuenta gratuita de GitHub, la página de Pages es pública aunque el repositorio sea privado.
