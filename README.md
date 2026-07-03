# Proyecto 2 — IE0435: Agente para predicción de series de tiempo eléctricas

Agente de inteligencia artificial (LLM local con Ollama) para el análisis y la predicción
de la demanda eléctrica nacional de Costa Rica (datos CENCE). El agente interpreta consultas
en lenguaje natural y decide qué herramienta usar para responder: ejecutar código, graficar,
predecir o **exportar resultados a Excel con gráficos**.

> **Base del proyecto.** Este trabajo extiende la versión desarrollada por
> **Erick Vargas Monge (C08215)** en el Proyecto Eléctrico
> (https://github.com/ErickVM7/Proyecto-Electrico). Todo el crédito de la arquitectura
> base del agente (patrón de *tool-calling*, herramientas `load_csv`, `code_exec`,
> `plot_data`, `predict_data`, `final_answer`) corresponde a ese trabajo previo. Se usa como base para el proyecto 2 de mi curso de IA.

## Aporte de esta versión (Proyecto 2)

Se incorporaron **dos herramientas nuevas** de las propuestas en el enunciado del curso:

| Herramienta | Función | Opción del enunciado |
|-------------|---------|----------------------|
| `export_excel` | Exporta datos e (históricos + predicción) a un `.xlsx` con **gráficos nativos de Excel** | Herramienta de visualización de datos y predicciones |
| `stats_excel` | Calcula valores estadísticos (media, desviación, cuartiles, asimetría, curtosis, etc.) y los exporta a Excel con **fórmulas dinámicas**, gráfico de medias e histograma | Herramienta para obtener valores estadísticos |

Ambas se integran al agente siguiendo el mismo patrón de las herramientas existentes y
quedan disponibles para que el LLM las invoque automáticamente.

## Estructura

```
.
├── main.py              # Agente principal (bucle + herramientas base)
├── excel_tools.py       # Archivo nuevo con herramientas export_excel y stats_excel
├── datos_limpios.csv    # Datos CENCE a 15 min (fechaHora, MW, MW_P)
├── obtencion_Datos.py   # Descarga de datos desde la API de CENCE
├── requirements.txt
├── results/             # Salidas .xlsx generadas por el agente
└── README.md
```

## Requisitos

- Python 3.11+
- [Ollama](https://ollama.com/download) instalado
- Paquetes de `requirements.txt` (incluye `openpyxl` para las salidas a Excel)

## Instalación

```bash
git clone git@github.com:sheyk99/Proyecto2-IE0435.git
cd Proyecto2-IE0435
python3 -m venv env
source env/bin/activate        # Windows: .\env\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Uso

```bash
python main.py
```

El agente abre un chat interactivo. Primero se cargan los datos y luego se le puede pedir
cualquier análisis en lenguaje natural. Ejemplos:

```
> carga el archivo datos_limpios.csv
> exporta los datos de setiembre a Excel con gráfica
> dame las estadísticas de MW y MW_P en Excel
> predice los próximos 3 días con prophet para MW y expórtalo a Excel
```

Los archivos `.xlsx` se generan en la carpeta `results/`.

## Herramientas nuevas — detalle

**`export_excel(columns, start_date, end_date, resample, include_forecast)`**
Vuelca la serie a una hoja *Datos* con un gráfico de líneas nativo. Como los datos son a
15 min (~35 000 filas), por defecto agrega a resolución horaria (`resample="H"`; también
`"D"` o `"15min"`) para que el gráfico sea legible. Si existe una predicción previa
(`predict_data`), agrega una hoja *Prediccion* con su propio gráfico.

**`stats_excel(columns, bins)`**
Calcula N, media, desviación estándar, mínimo, Q1, mediana, Q3, máximo, asimetría, curtosis
y coeficiente de variación mediante **fórmulas de Excel** que referencian una hoja oculta con
los datos crudos (la tabla se recalcula sola si cambian los datos). Incluye un gráfico de
barras de medias y un histograma de distribución.

## Autoría

- Versión base del agente: Erick Vargas Monge (C08215).
- Extensión Proyecto 2 (IE0435, I-2026): Sheyla Miller Segura C34919