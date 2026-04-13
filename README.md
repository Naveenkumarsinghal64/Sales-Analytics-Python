# 📊 Sales Data Analysis — FY 2024

A complete Sales Data Analysis desktop application with a dark-themed GUI, interactive charts, filters, and Excel export.

## 📁 Project Structure

```
sales-project/
│
├── main.py           ← Run this! Full Tkinter GUI with charts
├── data_loader.py    ← Data loading & all analysis functions
├── exporter.py       ← Excel report export with charts
├── sales_data.xlsx   ← Source data (480 transactions)
├── requirements.txt  ← Python dependencies
└── README.md
```

## ✨ Features

- **6 Tabs** — Dashboard, Monthly, Products, Regions, Sales Reps, Raw Data
- **KPI Cards** — Revenue, Profit, Margin, Orders, Units, Avg Order
- **Interactive Filters** — Month, Region, Product, Channel, Sales Rep
- **Charts** — Bar, Line, Pie charts with dark cinema theme
- **Excel Export** — Full report with 6 sheets + charts
- **480 transactions** — 10 products, 5 regions, 8 sales reps, 4 channels

## 🚀 Setup & Run

```bash
# 1. Create virtual environment
python -m venv venv
venv\Scripts\activate      # Windows
source venv/bin/activate   # Mac/Linux

# 2. Install dependencies
pip install -r requirements.txt

# 3. Run
python main.py
```

## 🧭 How to Use

1. **Dashboard tab** — Overview of all KPIs + charts
2. **Filters (left sidebar)** — Select Month / Region / Product etc. → Click "Apply Filters"
3. **Tabs** — Switch between Monthly, Products, Regions, Sales Reps views
4. **Export Excel** — Click the green button (top right) to save full report

## 🛠 Tech Stack

| Tool | Purpose |
|------|---------|
| Python 3.x | Core language |
| pandas | Data analysis |
| matplotlib | Charts & graphs |
| openpyxl | Excel export |
| tkinter | Desktop GUI (built-in) |
