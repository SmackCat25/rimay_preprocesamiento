# Preprocesamiento reproducible de un corpus quechua Collao–español

Pipeline en Python para un corpus bilingüe de voz segmentada. Reúne lo que antes estaba repartido entre notebooks y scripts: **emparejamiento de audios, lectura de Word/Excel, normalización ortográfica auditable, limpieza acústica, métricas de calidad y exportación de un diccionario/dataset**.

> **Alcance real:** este script **no corta** grabaciones largas, **no transcribe**, **no traduce** y **no valida** el quechua de manera autónoma. Los audios deben estar segmentados y contar con transcripciones. Los cambios ortográficos se documentan y se aprueban manualmente. Los IDs de hablante requieren verificación; un sufijo `(1)` no identifica una voz.

## Características

- Reconoce `CLI-`, `GEN-`, `DOC-` y `VOC-` con `e` (español) y `q` (quechua): `CLI-0001e.wav` ↔ `CLI-0001q.wav`; conserva la toma `(1)`, `v2`, etc.
- Acepta WAV separados por idioma (`audios-es`, `audios-qy`) **o mezclados** en una carpeta por fuente.
- Acepta tablas Word `.docx` (B01, B02, bloque 13/12) y Excel `.xlsx` con varias hojas (Holguer); también CSV con `id,text_spa,text_quy`.
- Deduplica **únicamente** parejas de archivos con ambos SHA-256 idénticos. Conserva conflictos de texto en un reporte. No fusiona por parecido de nombres o duración.
- Preserva texto original, apóstrofos y distinciones `q/k`, aspiración y glotalización. **No aplica reglas fonológicamente peligrosas por similitud.**
- Audio: mono, 16 kHz, filtro pasa-altos 70 Hz, recorte conservador, nivel −23 dBFS, pico máximo −1 dBFS, PCM 16 bits y relleno de 0,15 s.
- Genera `manifiesto.csv`, `diccionario_audios.csv`, `diccionario_audios.xlsx`, `id_map.csv` y reportes de calidad. Exportación Hugging Face opcional (`--hf`).
- No sobreescribe la salida ni elimina las grabaciones originales. Compatible con **Windows/PowerShell** y Python **3.11 o superior**.

## Instalación (Windows)

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Para exportar `dataset_hf/`:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-hf.txt
```

## A. Reconstruir el corpus **ya procesado** (caso histórico de 979 parejas)

Si tienes las dos carpetas con sus WAV procesados (`salida_preprocesamiento/` y `salida_preprocesamiento_unificado/`) y el CSV histórico `consolidacion_corpus/manifiesto_TOTAL.csv` que se generó en el proyecto, esta es la vía más corta. **El código no incorpora el manifiesto ni los audios al repositorio público**.

Copia `preprocesar.py` a la carpeta de trabajo que contiene esos archivos y ejecuta:

```powershell
py .\preprocesar.py consolidar --manifiesto .\consolidacion_corpus\manifiesto_TOTAL.csv --raiz . --salida .\salida_preprocesamiento_TOTAL_GitHub --verificar
py .\preprocesar.py consolidar --manifiesto .\consolidacion_corpus\manifiesto_TOTAL.csv --raiz . --salida .\salida_preprocesamiento_TOTAL_GitHub
```

En el caso histórico proporcionado, el manifiesto contiene **979 registros**, pero **el script no tiene esa cifra codificada**: comprueba los registros reales, las rutas y los WAV, y se detiene si falta alguno. Conserva los IDs `ak-` que ya figuran en el manifiesto y copia, sin modificarlos, los WAV de 16 kHz. Para crear también `dataset_hf/`, agrega `--hf` al segundo comando.

**Esta modalidad NO rehace la normalización ni arregla diferencias de texto.** El manifiesto consolidado anterior contiene discrepancias de transcripción que deben validarse con la grabación. Se recomienda conservar los reportes originales junto con la documentación de la entrega.

## B. Procesar nuevos bloques desde sus grabaciones segmentadas

1. Coloca los WAV y sus Word/Excel en `data/` (se ignora en Git).
2. Copia `config.example.toml` a `config.local.toml` y cambia las rutas `[[source]]` para que correspondan a tus carpetas.
3. Si dispones de reglas revisadas, colócalas en `private/` y configura sus rutas. Si no las tienes, elimina la sección `[corrections]` completa.
4. Inspecciona primero **sin modificar nada**:

```powershell
py .\preprocesar.py inspeccionar --config .\config.local.toml
```

5. Procesa todo, generando audios, manifiesto, reportes y diccionario:

```powershell
py .\preprocesar.py ejecutar --config .\config.local.toml
```

Las correcciones explícitas se **proponen** en `reporte/texto_corregido.csv`, pero no se aplican al texto por defecto. Después de revisarlas, usa una carpeta de salida **nueva** y:

```powershell
py .\preprocesar.py ejecutar --config .\config.local.toml --salida .\outputs\corpus_con_correcciones --aplicar-correcciones
```

Para aplicar además las filas contextuales con estado `PROPONER` (revisión humana requerida), añade `--aceptar-propuestas`. Las filas `APROBADA/VALIDADA` se aplican con `--aplicar-correcciones`.

Para generar el dataset de Hugging Face añade `--hf` a `ejecutar`.

### Archivos de salida

```text
outputs/corpus_2026/
├── audio_16k/
│   ├── quy/                 # WAV procesados, id ak-XXXXX
│   └── spa/
├── diccionario_audios.xlsx # 11 columnas compatibles con el formato anterior
├── diccionario_audios.csv
├── manifiesto.csv          # incluye texto original, toma, huella, métricas y motivo de exclusión
├── id_map.csv               # conserva IDs entre futuras corridas
├── dataset_hf/              # solo con --hf
└── reporte/
    ├── sin_pareja.csv
    ├── sin_texto.csv
    ├── duplicados_exactos.csv
    ├── advertencias.csv
    ├── por_fuente.csv
    ├── texto_corregido.csv
    ├── palabras_nuevas.csv
    ├── revisar.csv
    ├── excluidos.csv
    └── resumen.json
```

La misma oración (`id_base`) se envía al mismo split, aunque tenga varias tomas. Eso **no garantiza** independencia entre hablantes ni entre oraciones semánticamente equivalentes. Los resultados deben auditarse antes de comparar modelos.

## Reutilizar los IDs al incorporar nuevos bloques

En la segunda corrida usa el `id_map.csv` de la ejecución anterior:

```powershell
py .\preprocesar.py ejecutar --config .\config.local.toml --salida .\outputs\corpus_ampliado --id-map .\outputs\corpus_2026\id_map.csv
```

El mapeo utiliza fuente, ID original, toma y huellas de ambos WAV. Si cambia la grabación, recibe un nuevo ID para evitar asociar el antiguo identificador con otro sonido.

## Revisión manual y límites

- **En qué consiste lo manual:** segmentación, verificación de toma/hablante, corrección lingüística y comprobación de que el audio contiene la transcripción atribuida.
- **Qué hace el programa:** emparejamiento por nombre, auditoría de duplicados exactos, procesamiento acústico, alertas estadísticas, exportaciones.
- Un archivo sin su `e/q`, sin traducción o con colisión de nombre queda informado y no se inventa una pareja.
- La comparación de variantes solo usa equivalencias **explícitas** del CSV. No decide que `k`, `kh`, `k'`, `q`, `qh` y `q'` significan lo mismo.
- Algunos textos de B01 y B02 emplean convenciones ortográficas distintas; el script no las reconcilia a ciegas.
- Si dos fuentes presentan el mismo audio binario con transcripciones distintas, se reporta y se conserva una sola copia; corresponde decidir manualmente cuál texto usar.
- Para reproducibilidad pública, publique el código, un ejemplo de configuración y documentación. **No publique grabaciones, Word/Excel, nombres de hablantes, transcripciones o modelos** sin confirmar permisos, licencias y consentimiento de las personas grabadas.
- Este paquete no es una certificación de calidad lingüística del corpus.

## Pruebas

```powershell
py -m pip install pytest
py -m pytest -q
```

Se crean audios sintéticos en directorios temporales. **El repositorio no contiene ninguna grabación real.**

## Procedencia

Refactorización del flujo original proporcionado por el equipo: `preprocesamiento_audios.ipynb`, `preprocesamiento_UNIFICADO_con_revision_Collao.ipynb`, `separar_audios.py`, `regenerar_diccionario.py` y `consolidar_corpus_windows.py`. Se mantienen sus parámetros acústicos principales; se eliminan los pasos dependientes de rutas y números específicos.

**Licencia:** pendiente de elección y autorización de los colaboradores propietarios del código original. No se adjunta una licencia automática.
