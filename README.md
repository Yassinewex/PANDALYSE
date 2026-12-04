# 🐼 Pandalyse — Overview

## 📌 Overview
**Pandalyse** is an intelligent web-based data analysis application built with Python and Streamlit. It lets users upload datasets (**CSV**, **Excel**, **TXT/TSV**, **PDF**) and query them in natural language across **French**, **Arabic**, **Darija**, and **English** to generate descriptive statistics, data quality diagnostics, interactive charts, controlled Python code, and multi-format exports (**PDF**, **Excel**, **CSV**, and `.py` scripts).

---

## ✨ Key Features
* 💬 **Multilingual Natural Language Queries:** Ask questions and run data analysis in **French**, **Arabic**, **Darija**, and **English**.
* 📂 **Multi-Format Data Ingestion:** Load and inspect datasets from **CSV**, **Excel**, **TXT/TSV**, and **PDF** files.
* 📊 **Analytics, Quality Diagnostics & Visualizations:** Automated statistical summaries, data quality checks, and interactive charts powered by **pandas**, **NumPy**, **Matplotlib**, and **Plotly**.
* 🐍 **Controlled Python Code & Multi-Format Exports:** Generates controlled Python analysis code and exports results to **PDF**, **Excel**, **CSV**, and standalone `.py` scripts.

---

## 🗂️ Project Structure
```text
PANDALYSE/
├── pandalyse_project/
│   ├── pandalyse_agent.py          # Main Streamlit application & analysis agent
│   ├── requirements.txt            # Python dependencies
│   ├── .streamlit/
│   │   └── config.toml             # Streamlit UI & server configuration
│   ├── sample_datasets/
│   │   └── Dataset_ozone.pdf       # Sample dataset for testing
│   └── outputs/                    # Generated reports, charts & exported files
├── Pandalyse rapport 5.pdf         # Full project report
├── Pandalyse_presentation.pptx     # Presentation slides
└── readme.txt                      # Deployment & execution guide
```

---

## 🚀 Installation & Usage
1. **Clone the repository and enter the project directory:**
```bash
git clone [https://github.com/Yassinewex/PANDALYSE.git](https://github.com/Yassinewex/PANDALYSE.git)
cd PANDALYSE/pandalyse_project
```

2. **Install Python dependencies:**
```bash
pip install -r requirements.txt
```

3. **Run the Streamlit application:**
```bash
streamlit run pandalyse_agent.py
```
