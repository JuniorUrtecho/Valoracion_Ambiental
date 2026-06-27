# Salarios de Fiscales Adjuntos — Ministerio Público (Perú)

Herramientas para descargar la planilla de **Personal** del Portal de
Transparencia Estándar (PTE) del Ministerio Público (Fiscalía de la Nación,
`id_entidad=10044`) y calcular el salario de los **Fiscales Adjuntos**
(Provincial / Superior / Supremo).

Página objetivo:
<https://www.transparencia.gob.pe/personal/pte_transparencia_personal.aspx?id_entidad=10044&id_tema=32&ver=>

## Importante: red

El PTE vive en `*.gob.pe`. El entorno de **Claude Code on the web bloquea ese
dominio** por política de egreso, así que la descarga **no funciona desde ahí**
(falla con `403 Forbidden` del proxy). Ejecútalo desde una red con salida libre:

- **Google Colab** (recomendado, red abierta): abre `notebooks/fiscalia_salarios_colab.ipynb`.
- Tu máquina local.

## Opción A — Google Colab

1. Sube `notebooks/fiscalia_salarios_colab.ipynb` a <https://colab.research.google.com>.
2. Ajusta `YEAR` y `MONTH` en la primera celda.
3. *Entorno de ejecución → Ejecutar todas*. Imprime el promedio por tipo de
   fiscal adjunto y guarda el Excel descargado.

## Opción B — Script local

```bash
pip install requests beautifulsoup4 lxml pandas

python scripts/fiscalia_salarios.py --inspect            # ver años/meses/botones
python scripts/fiscalia_salarios.py --year 2026 --month 5
python scripts/fiscalia_salarios.py --year 2026 --month 5 --save planilla.xls
```

## Cómo funciona

La página es un formulario **ASP.NET WebForms**. El script:

1. Hace GET y lee los campos ocultos del `ViewState`
   (`__VIEWSTATE`, `__EVENTVALIDATION`, …).
2. Selecciona el **año** mediante un postback (que repuebla los meses).
3. Selecciona el **mes** y dispara la descarga del Excel.
4. Parsea el archivo (el PTE suele entregar un `.xls` que en realidad es una
   tabla HTML), filtra las filas `FISCAL ADJUNTO` y calcula promedio, mínimo y
   máximo por subtipo.

Los nombres de los controles se detectan por heurística (años de 4 dígitos,
meses por nombre, botón con texto *Excel/Descargar/Exportar*). Si el portal
cambia, usa `--inspect` (o la celda de inspección del notebook) para ver los
nombres reales y ajustarlos.
