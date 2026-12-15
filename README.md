# Customer Cases Dashboard (PQRS)

Interactive dashboard to analyze customer **Requests, Complaints, Claims and Suggestions** (PQRS, by its Spanish acronym):
volume, statuses, response times, deadline compliance and, above all, **which quality failures affect which products**.
It reads the Excel file exported by the case management system directly and refreshes itself.

[![Tests](https://github.com/McEsteban/tablero-gestion-pqrs/actions/workflows/pruebas.yml/badge.svg)](https://github.com/McEsteban/tablero-gestion-pqrs/actions/workflows/pruebas.yml)
![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-1.50+-FF4B4B?logo=streamlit&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-2-150458?logo=pandas&logoColor=white)
![Plotly](https://img.shields.io/badge/Plotly-interactive%20charts-3F4F75?logo=plotly&logoColor=white)

<p align="center"><img src="docs/tablero.png" width="900" alt="Overview with fictitious data"></p>

> The included data is **100% fictitious** and is generated with `data/generar_datos_demo.py`.
> No customer, product or person corresponds to reality.

---

## What it shows

| Section | Content |
|---|---|
| **Overview** | Total, closed, open and overdue cases and affected units · cases by status, request type, site and requester type · monthly trend and year-over-year comparison. |
| **Statuses and times** | Average classification, handling and closing days · distribution by range (same day, 1–3, 4–7, 8–15, more than 15) · load by responsible process. |
| **Case flow** | Assignment by case handler and by action owner. |
| **Product quality** | Top failed standards · lookup **by product** (which failures it has) or **by failure type** (which products show it) · affected units · product × failure heat map. |
| **By requester** | Failed standards by requester type and the products behind each main failure, in the weekly report format. |
| **Channel and location** | Cases by channel (internal, phone, social media, email) and by country and city. |
| **Data** | Full filtered table with CSV download. |

The sidebar filters (site, status, request type, process, date range) apply to the whole dashboard.

---

## How to run it

```bash
python -m venv .venv
.venv\Scripts\activate                 # Linux/macOS: source .venv/bin/activate
pip install -r requirements.txt
streamlit run app/app.py               # opens http://localhost:8501
```

The repository already includes `data/pqrs_demo.xlsx`. To generate another fictitious dataset:
```bash
python data/generar_datos_demo.py --casos 5000 --semilla 7
```

### Using it with real data
Put the exported Excel file (`.xls` or `.xlsx`) in `data/`. Exports from the original Spanish-language system are
accepted as they are: their headers are mapped to the English column names on load. The dashboard picks
**the most recent file** and refreshes every 15 minutes (or with "🔄 Refresh now").
The `.gitignore` prevents committing any Excel file in `data/` other than the demo one.

## Tests
```bash
pytest -q        # loads the dashboard headlessly and goes through every option looking for errors
```

---

*Author: Esteban Mayorga Castro*
