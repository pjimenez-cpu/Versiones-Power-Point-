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

---

## Variante B — Fidelidad visual total (fondo renderizado + texto editable)

`Moto_Repuestos_Monterrey.pptx` (32 láminas, 16:9 · 1920×1080) es una segunda
versión con un enfoque distinto, pensada para que **se vea idéntica al HTML**:

- Cada lámina lleva una **imagen de fondo de alta resolución** (3840×2160) con
  todo el diseño rasterizado: gráfico SVG, barras, paneles, gradientes y números
  decorativos — es decir, **todos los gráficos quedan como imagen**.
- Encima se colocan **cuadros de texto nativos y editables**, posicionados con la
  geometría real medida en el navegador (Chromium) y con el color/peso/tamaño de
  cada fragmento (incluido el acento naranja inline).

Conserva la tipografía original por nombre (`Inter` / `Visby CF`); si la máquina
no las tiene, PowerPoint sustituye por una sans equivalente.

### Regenerar la Variante B
```bash
pip install python-pptx playwright
python3 -m playwright install chromium
cd build
python3 render.py      # mide texto + rasteriza fondos (texto oculto) -> assets/ + slides.json
python3 build_pptx.py  # arma el .pptx (fondo + cuadros de texto)
python3 verify.py      # opcional: previsualización de control en build/qa/
```

Archivos del flujo en `build/`: `source.html` (entrada), `render.py`,
`build_pptx.py`, `verify.py`.
