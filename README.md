Sales Data Analysis — FY 2024

This project is a desktop-based sales analytics application built using Python.
It helps in analyzing business performance using interactive charts, filters, and automated reports.

Project Structure
sales-project/
├── main.py → Main GUI application
├── data_loader.py → Data processing and analysis logic
├── exporter.py → Excel report generation
├── sales_data.xlsx → Dataset (480 records)
├── requirements.txt → Required libraries

Features
• Interactive dashboard with key business KPIs (Revenue, Profit, Margin)
• Multiple views: Monthly, Product-wise, Region-wise, Sales Rep analysis
• Dynamic filtering system for better data exploration
• Graphical insights using bar, line, and pie charts
• Excel report generation with structured sheets and charts

Setup & Run

1. Create virtual environment
   python -m venv venv

2. Activate environment
   venv\Scripts\activate

3. Install dependencies
   pip install -r requirements.txt

4. Run the application
   python main.py

Tech Stack
Python, Pandas, Matplotlib, Tkinter, OpenPyXL

