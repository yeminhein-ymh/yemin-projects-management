# Web-Based Project Management Dashboard

A Notion-style Streamlit dashboard for project tracking.

## Features
- Overall Project Summary on first page
- Task Summary on first page
- Individual Project page
- Project Overview
- Major Task table
- Task table
- Weighted project progress calculation
- Editable data tables
- Excel data source: `project_data.xlsx`

## How to Run

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Progress Formula

Overall Project Progress is calculated from the Major Tasks table:

```text
Overall Progress % = SUM(Major Task Weight % × Major Task Progress %) / SUM(Major Task Weight %)
```

Example:
- Design weight = 20%, progress = 60%
- Authority weight = 15%, progress = 30%
- Procurement weight = 20%, progress = 10%

The dashboard calculates the weighted project progress automatically.

## Main Files
- `app.py` — dashboard application
- `project_data.xlsx` — project, major task, and task database created automatically on first run
- `requirements.txt` — required Python packages
