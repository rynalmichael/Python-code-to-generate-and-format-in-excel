# Product Ongoing Report Automation

## 📌 Overview
This project automates the generation of a report in Excel using a **Python script** triggered directly from **Excel VBA**.  
It connects to the database, retrieves data via stored procedures, performs transformations and formatting in Python, and then opens the generated report in Excel.

**Key Features**
- Data retrieval from SQL Server via stored procedures
- Data transformation and lookups using `pandas`
- Advanced Excel formatting with `openpyxl`
- Fully automated from a single button click in Excel
- Auto-install of missing Python packages

---

## 🛠 Requirements

### **Software**
- Windows OS
- Microsoft Excel (with VBA enabled)
- Python 3.10+ installed
- Git (for version control)

### **Python Packages**
The script will auto-install any missing packages, but the main dependencies are:
- `pandas`
- `openpyxl`
- `pyodbc`

---

## 📂 Project Structure

