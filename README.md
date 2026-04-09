# Teacher Audit Dashboard - Centro de Idiomas Continental 📊

This project provides an automated solution for auditing teacher performance based on student grade retention rates. It processes academic data to identify sections and teachers exceeding the 7% disapproval threshold.

## 🚀 Features
- **Data Processing:** Automated cleaning and KPI calculation using Python and Pandas.
- **Web Interface:** Interactive dashboard built with Streamlit.
- **Reporting:** Export processed results directly to formatted Excel files.
- **Smart Metrics:** Unique teacher tracking to avoid redundant alerts across multiple sections.

## 🛠️ Tech Stack
- **Language:** Python 3.x
- **Libraries:** Streamlit, Pandas, Openpyxl
- **Deployment:** Streamlit Community Cloud

## 📁 Project Structure
- `app.py`: Main Streamlit application (Web version).
- `auditoria_docente_resumen.py`: Core logic for desktop/local processing.
- `requirements.txt`: Project dependencies for cloud deployment.

## 📋 How to Use
1. Upload the `secciones.csv` file through the web interface.
2. Review the metrics and the preview table.
3. Download the generated Excel report for official auditing.

---
*Developed by Felix - Analytics Engineer*