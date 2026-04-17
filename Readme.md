# 📊 MetricEngine — SaaS Financial Analytics Pipeline

An end-to-end **config-driven SaaS analytics system** that transforms raw Excel data into structured KPIs, financial reports, and an interactive dashboard.

---

# 🚀 Overview

MetricEngine is designed to automate **financial reporting and analytics for SaaS businesses**.

It processes raw, messy Excel inputs and converts them into:

* Clean datasets
* Structured KPI reports
* Interactive dashboards
* Scenario-based business insights

---

# 🎯 Objective

* Automate SaaS financial reporting
* Standardize inconsistent Excel data
* Generate actionable KPIs
* Enable decision-making through analytics

---

# 🧠 System Architecture

```text
Raw Excel Files
      ↓
excel_fixer
      ↓
kpi_identifier
      ↓
config_generator
      ↓
excel_highlighter (optional)
      ↓
engine/kpi.py
      ↓
kpi_summary.csv + reports
      ↓
Streamlit Dashboard
```

---

# ⚙️ End-to-End Workflow

## 📥 1. Data Ingestion

Accepts multiple raw Excel inputs:

* Customer data
* Revenue data
* Expense data (HR, marketing, etc.)

---

## 🧹 2. Data Cleaning & Transformation

Pipeline modules:

* `excel_fixer.py` → cleans & normalizes data
* `kpi_identifier.py` → detects KPI columns
* `config_generator.py` → creates mapping config
* `excel_highlighter.py` → highlights key fields

### Outputs:

* `clean/` → cleaned datasets
* `fixed/` → corrected datasets
* `highlighted/` → flagged issues

---

## 📊 3. KPI Computation

Core engine:

```bash
engine/kpi.py
```

Computes:

### 📈 Revenue Metrics

* MRR, ARR
* Growth rates

### 👥 Customer Metrics

* Churn
* Retention (GRR, NRR)

### 💰 Financial Metrics

* Gross Margin
* Net Profit
* Burn Rate

### ⚡ Unit Economics

* LTV
* CAC
* LTV:CAC Ratio
* Payback Period

---

## 📈 4. Report Generation

Generates:

* KPI summary reports
* Multi-sheet Excel analytics
* Financial insights

Outputs:

```bash
clients/<client>/output/
 ├── clean/
 ├── fixed/
 ├── highlighted/
 ├── kpi/
 │    └── kpi_summary.csv
 ├── kpi_report.xlsx
 └── reports/
```

---

## 📊 5. Interactive Dashboard

### File:

```bash
dashboard.py
```

### Features:

* KPI cards
* Interactive charts (Plotly)
* Multi-tab analytics
* Auto-generated insights
* Scenario modeling
* Dark / Light theme

---

## 🔬 Scenario Modeling

Simulate business changes:

* Revenue
* Expenses
* Customer growth
* Churn

👉 Instantly recalculates:

* Profit
* Margins
* CAC
* LTV

---

# 📂 Project Structure

```bash
project-root/
│
├── engine/
│   └── kpi.py
│
├── clients/
│   └── technova/
│        ├── input/
│        │    ├── customer.xlsx
│        │    ├── revenue.xlsx
│        │    ├── expenses.xlsx
│        │    └── ...
│        │
│        └── output/
│             ├── clean/
│             ├── fixed/
│             ├── highlighted/
│             ├── kpi/
│             │    └── kpi_summary.csv
│             ├── kpi_report.xlsx
│             └── reports/
│
├── excel_fixer.py
├── kpi_identifier.py
├── config_generator.py
├── excel_highlighter.py
├── dashboard.py
└── requirements.txt
```

---

# ⚡ Installation

## 1️⃣ Clone Repository

```bash
git clone <your-repo-url>
cd <project-folder>
```

---

## 2️⃣ Create Virtual Environment

```bash
python -m venv venv
```

Activate:

```bash
venv\Scripts\activate     # Windows
source venv/bin/activate  # Mac/Linux
```

---

## 3️⃣ Install Dependencies

```bash
pip install -r requirements.txt
```

OR

```bash
pip install streamlit pandas numpy plotly openpyxl rich
```

---

# 🚀 How to Run (Complete Flow)

## 🔹 Step 1: Process Excel Data

```bash
python excel_fixer.py
python kpi_identifier.py
python config_generator.py
python excel_highlighter.py
```

---

## 🔹 Step 2: Generate KPIs

```bash
python engine/kpi.py --client technova
```

---

## 🔹 Step 3: Run Dashboard

```bash
streamlit run dashboard.py -- --client technova
```

OR

```bash
streamlit run dashboard.py
```

---

# 📊 Screenshots

## 📄 KPI Report

![KPI Report](clients/technova/assets/excel_output.png)

## 📈 Dashboard

![Dashboard](clients/technova/assets/dashboard.png)

---

# 💡 Key Features

* End-to-end automated pipeline
* Config-driven KPI mapping
* Multi-stage data processing
* Interactive dashboard
* Scenario simulation
* Scalable multi-client architecture

---

# 🛠️ Tech Stack

* Python
* Pandas
* NumPy
* Plotly
* Streamlit
* OpenPyXL

---

# 🎯 Use Cases

* SaaS financial reporting
* FP&A analysis
* Startup dashboards
* Investor reporting
* KPI tracking systems

---

# 🔮 Future Improvements

* Database integration
* API ingestion
* Authentication system
* Cloud deployment
* Forecasting models

---

# 👨‍💻 Author

**Tanish Khandelwal**

🔗 https://www.linkedin.com/in/tanish-khandelwal16/
🐙 https://github.com/tanishkhh16

---

# ⭐ Final Note

This project is not just a dashboard —
it is a **complete SaaS analytics engine** combining data engineering, financial modeling, and product design.
