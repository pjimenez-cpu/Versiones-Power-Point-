# MRM · Escucha Social (Mayo–Junio 2026) — Versión PowerPoint

Conversión del reporte HTML (design system Artool) a PowerPoint **editable**,
con los gráficos de datos incrustados como **imágenes**.

## Archivos
- `MRM_Escucha_Social_Mayo-Junio_2026.pptx` — presentación final (31 láminas, 16:9 · 1920×1080).
- `gen_charts.py` — genera las imágenes de los gráficos (matplotlib, estilo Artool) en `build/charts/`.
- `build_pptx.py` — reconstruye el deck en python-pptx (texto nativo editable + gráficos como imagen).
- `render_preview.py` — renderizador de verificación (PIL) para revisar el encuadre lámina a lámina.

## Regenerar
```bash
pip install python-pptx matplotlib Pillow
python3 gen_charts.py
python3 build_pptx.py
```

## Notas
- Texto, tablas, barras y "pills" son objetos nativos editables en PowerPoint.
- Los gráficos (curva diaria, comparativas de barras, barra de sentimiento) van como PNG en `build/charts/`.
- Tipografía: Arial (sustituto seguro de Inter/Visby CF). Acento de marca: #FF5A1F.
