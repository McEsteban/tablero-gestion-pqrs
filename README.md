# Tablero de Gestión de PQRS

Tablero interactivo para analizar **Peticiones, Quejas, Reclamos y Sugerencias** de clientes: volumen, estados,
tiempos de respuesta, cumplimiento de plazos y, sobre todo, **qué fallas de calidad afectan a qué productos**.
Lee directamente el Excel que exporta el sistema de PQRS y se actualiza solo.

[![Pruebas](https://github.com/McEsteban/tablero-gestion-pqrs/actions/workflows/pruebas.yml/badge.svg)](https://github.com/McEsteban/tablero-gestion-pqrs/actions/workflows/pruebas.yml)
![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-1.50+-FF4B4B?logo=streamlit&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-2-150458?logo=pandas&logoColor=white)
![Plotly](https://img.shields.io/badge/Plotly-gráficos%20interactivos-3F4F75?logo=plotly&logoColor=white)

<p align="center"><img src="docs/tablero.png" width="900" alt="Resumen general con datos ficticios"></p>

> Los datos incluidos son **100 % ficticios** y se generan con `data/generar_datos_demo.py`.
> Ningún cliente, producto ni persona corresponde a la realidad.

---

## Qué muestra

| Sección | Contenido |
|---|---|
| **Resumen general** | Total de casos, cerrados, abiertos, vencidos y unidades afectadas · casos por estado, tipo de solicitud, sede y tipo de solicitante · tendencia mensual y comparativo entre años. |
| **Estados y tiempos** | Días promedio de clasificación, gestión y cierre · distribución por rangos (mismo día, 1–3, 4–7, 8–15, más de 15) · carga por proceso responsable. |
| **Responsables** | Asignación por responsable del trámite y de la acción. |
| **Calidad de producto** | Top de estándares incumplidos · consulta **por producto** (qué fallas tiene) o **por tipo de falla** (qué productos la presentan) · unidades afectadas · mapa de calor producto × falla. |
| **Origen y ubicación** | Casos por canal (interno, telefónico, redes, correo) y por país y ciudad. |
| **Datos** | Tabla completa filtrada con descarga en CSV. |

Los filtros de la barra lateral (sede, estado, tipo de solicitud, proceso, rango de fechas) aplican a todo el tablero.

---

## Cómo ejecutarlo

```bash
python -m venv .venv
.venv\Scripts\activate                 # Linux/macOS: source .venv/bin/activate
pip install -r requirements.txt
streamlit run app/app.py               # abre http://localhost:8501
```

El repositorio ya trae `data/pqrs_demo.xlsx`. Para generar otro juego de datos ficticios:
```bash
python data/generar_datos_demo.py --casos 5000 --semilla 7
```

### Usarlo con datos reales
Coloque el Excel exportado (`.xls` o `.xlsx`, con las mismas columnas) en `data/`. El tablero toma
**el archivo más reciente** y se refresca cada 15 minutos (o con «🔄 Actualizar ahora»).
El `.gitignore` impide subir a Git cualquier Excel de `data/` que no sea el de demostración.

## Pruebas
```bash
pytest -q        # carga el tablero sin navegador y recorre todas sus opciones buscando errores
```

---

*Autor: Esteban Mayorga Castro*
