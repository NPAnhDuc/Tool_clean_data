<div align="center">

# 🧹 XuLy v4 — Test-case Excel Processor

Upload an Excel of test cases → clean IDs → auto-label every row with **status, reason and source** → download + dashboard.

![Python](https://img.shields.io/badge/Python-3776AB?style=flat-square&logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?style=flat-square&logo=streamlit&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-150458?style=flat-square&logo=pandas&logoColor=white)
![Altair](https://img.shields.io/badge/Altair-charts-4C78A8?style=flat-square)

</div>

### ✨ What it does

- 🧽 **Clean** — normalizes `ID`, `FIP References`, `System Req`
- 📏 **Rules first** — keyword + feature-tag + voice-command rules decide clear cases fast
- 🤖 **AI fallback** — unclear rows go to an LLM; result parsed into `AI_Status` / `AI_Reason`
- 📊 **Dashboard** — pie charts by status and reason, then export to `.xlsx`

### 🚀 Run

```bash
pip install streamlit pandas altair openpyxl
streamlit run streamlit_app.py     # web UI
python XuLy_v4.py                  # CLI
```

| File | |
|---|---|
| `XuLy_v4.py` | Rule engine + AI analysis (`analyze_row`) |
| `streamlit_app.py` | Upload, progress, dashboard, download |
