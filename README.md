# UTB Scopus Dashboard

Caracterización bibliométrica de la producción científica de la **Universidad Tecnológica de Bolívar** a partir de exports de Scopus, con cuartiles de Scimago JR 2025 y CiteScore 2025.

El proyecto tiene **dos capas** que no se mezclan:

| Capa | Archivo | ¿Se publica? | Depende de | Qué muestra |
|---|---|---|---|---|
| Institucional | `index.html` (+ `tables.xlsx`) | Sí (GitHub Pages) | Solo de la afiliación UTB en Scopus | Producción por año y tipo, cuartiles, áreas, citas, revistas, artículos más citados |
| Docentes | `docentes.html` (+ `interno/autores_pivot_cuartiles.xlsx`, interno) | **Sí**, enlazada desde `index.html`; se genera en local y se sube con `publicar.sh` | Lista de planta con ID de Scopus | H-index por docente y categorías (C1, C2, C3), CNA, IRC, colaboración, tabla pivot |

**Regla de la capa institucional:** un documento es producción UTB si Scopus lo devolvió por afiliación UTB o si alguna de sus afiliaciones menciona a la UTB (se toleran errores de escritura como "Tenologica de Bolivar" o "Bolvar"; se excluyen "Simón Bolívar" y "Colegio Mayor de Bolívar"). Cuenta igual el documento de un estudiante, un colaborador o un exprofesor: es la definición que usan Scopus y SciVal. No hay ninguna lista de docentes de por medio.

## Estructura de la carpeta

```
build_dashboard.py            genera todo (ver "Cómo se ejecuta")
generar_consultas_auid.py     arma las consultas AU-ID para Scopus a partir de la lista de planta
requirements.txt              dependencias (pandas, numpy, openpyxl)
.github/workflows/            build automático en GitHub Actions (solo capa pública)
.gitignore                    excluye interno/, la lista de planta y la salida por docente

exports/utb/                      1 export de Scopus por AFILIACIÓN UTB (si hay varios se usa el más reciente)
exports/authors/                  3 exports por ID de autor de la planta (uno por consulta; se unen)
scimagojr 2025.csv                cuartiles Scimago
CiteScore 2025.xlsx               cuartiles CiteScore
Base de Datos Scopus 2025.xlsx    lista de planta con ID de Scopus (hoja "DOCENTES DE PLANTA 2025-2")

index.html, docentes.html, tables.xlsx   SALIDAS PÚBLICAS
interno/                          SALIDAS INTERNAS (nunca publicar):
                                  autores_pivot_cuartiles.xlsx, consultas_scopus_AUID.txt,
                                  autores_utb_faltantes.xlsx
lineas_investigacion/             asociación de publicaciones con líneas de investigación (independiente)
```

## Cómo se actualizan los datos

Cada actualización son **4 exports de Scopus**: 1 por afiliación UTB y 3 por ID de autor. Se guardan tal como los entrega Scopus (`export_<id>_<fecha>.csv`), sin renombrar ni unir, en `exports/`:

1. **`exports/utb/` — export por afiliación** (obligatorio). En Scopus → *Advanced search*:

   ```
   (AFFIL("Tecnologica de Bolivar") OR AFFIL("Tecnológica de Bolívar") OR AFFIL("Technological University of Bolivar") OR AFFIL(UTB AND Cartagena)) AND PUBYEAR > 2019
   ```

   También sirve la versión por ID de afiliación: `AF-ID(<id>) AND PUBYEAR > 2019` (si Scopus lista varias variantes del nombre, un `AF-ID` por cada una). Exportar a **CSV con todos los grupos de campos**. Dejar un solo archivo en la carpeta.

2. **`exports/authors/` — 3 exports por ID de autor** (para la capa de docentes y para recuperar documentos con afiliación mal escrita). Ejecutar `python3 generar_consultas_auid.py`; escribe `interno/consultas_scopus_AUID.txt` con 3 consultas (bloques de 40 IDs de la lista de planta). Pegar cada una en *Advanced search*, exportar a CSV (mismos campos) y guardar los 3 archivos en `exports/authors/`. **Reemplazar** los de la vez anterior: no dejar versiones viejas ni duplicadas. Si se agregan docentes a la lista, volver a generar las consultas (los bloques cambian).

   El script comprueba la completitud: todo documento del export UTB firmado por un docente de la lista debe estar también en los exports de autores. Si falta un archivo o quedó incompleto, imprime una advertencia `⚠️ ATENCIÓN` y los H-index de `docentes.html` saldrían por debajo de los reales.

3. **Lista de planta.** Mantenerla como lista **histórica**: no borrar a quienes terminan contrato, para no perder su producción en la vista de docentes. Los docentes con ID `0` (sin perfil Scopus) no se pueden cubrir. Solo afecta a `docentes.html`; la capa institucional no la usa.

## Cómo se ejecuta

```bash
pip install -r requirements.txt
python3 build_dashboard.py                  # capa pública + capa interna (si existe la lista de planta)
PUBLIC_BUILD=1 python3 build_dashboard.py   # solo la capa pública (lo que corre GitHub Actions)
```

GitHub Actions (`.github/workflows/build-dashboard.yml`) corre con `PUBLIC_BUILD=1` cuando cambia algo en `exports/`, el script o `scimagojr 2025.csv`, y los días 1 y 15 de cada mes. Solo publica `index.html` y `tables.xlsx`.

## Publicar en GitHub

**Una sola vez** (conecta la carpeta con tu repositorio sin tocar tus archivos):

```bash
./configurar_git.sh https://github.com/USUARIO/REPO.git
```

**Cada actualización** (después de `python3 build_dashboard.py`):

```bash
./publicar.sh                      # mensaje automático con la fecha
./publicar.sh "Datos Scopus enero" # o con tu mensaje
```

`publicar.sh` hace `add` + `commit` + `pull --rebase` + `push`. Nunca sube `interno/`, el roster
(`Base de Datos Scopus*.xlsx`) ni `lineas_investigacion/lineas_investigacion.xlsx`: si alguna vez
se subieron, los saca del repositorio (siguen en el historial anterior) y aborta si alguno aparece en el commit.
Tras el push, GitHub Actions regenera `index.html`/`tables.xlsx` (resultado idéntico al local).

## Validación

El conteo anual de la capa institucional se compara con el informe de Elsevier para la UTB (SciVal): 2020 a 2024 coinciden con diferencias de 0 a 2 documentos por año. En el año más reciente la diferencia depende de la fecha de corte de cada fuente.

## Definiciones (capa de docentes)

- **H-index:** mayor *h* tal que el docente tiene *h* documentos con al menos *h* citas, tomando los años y la afiliación seleccionados. Incluye todos los tipos de documento, con o sin cuartil. Las citas son las acumuladas a la fecha del export.
- **Categorías:** C1 (H 5–9), C2 (H 10–12), C3 (H ≥ 13).
- **CNA:** promedio de citas ÷ (año actual − año de publicación + 1).
- **IRC:** promedio de citas ÷ mediana de citas de los documentos del mismo año y tipo en el corpus de la planta. No equivale al FWCI de Scopus.
- **Afiliación "cualquiera":** cuenta todos los documentos del docente, aunque los haya firmado bajo otra institución; **"solo UTB"** cuenta los que declaran la UTB.

## Privacidad

`docentes.html` es pública (con `noindex` para buscadores) y muestra nombres, H-index y rankings individuales. `interno/` contiene el pivot Excel y listados de trabajo. Está en `.gitignore` y no debe subirse a un repositorio público. Si la lista de planta o algún archivo interno ya estuvo en un repositorio público, quitarlo con `git rm --cached <archivo>`; seguirá visible en el historial hasta reescribirlo.

## Líneas de investigación

`lineas_investigacion/match_lineas.py` asocia cada publicación de docentes con las líneas de `Book_GIUTB.xlsx` mediante similitud TF-IDF (usa un diccionario de traducciones español → inglés) y escribe `lineas_investigacion.xlsx` (por docente: no publicar). Requiere `scikit-learn` (`lineas_investigacion/requirements.txt`). Se ejecuta desde cualquier lugar: `python3 lineas_investigacion/match_lineas.py`.

## Créditos

Desarrollado por D. Sierra-Porta, Universidad Tecnológica de Bolívar. Datos: Scopus, Scimago JR 2025, CiteScore 2025.
