# 📱 Mobile Phone Sales Analyzer

A Python project that analyzes mobile phone sales data 
and generates a formatted Excel report automatically.

## 🛠️ Technologies Used
- Python
- Pandas
- OpenPyXL

## ✨ Features
- Reads sales data and calculates total revenue
- Calculates GST (18%) and Final Total
- Finds most and least sold phones
- Generates formatted Excel report with:
  - Color coded rows
  - Currency formatting
  - Sales summary
  - Bar Chart (Phone vs Revenue)

## 📂 Project Structure
Phone-sales-analyzer/
│
├── Mobile_phone_Sales_Analyzer.py  # main file
├── sales.xlsx                      # input data
└── output_folder/                  # generated report

## 🚀 How to Run
1. Install dependencies
   pip install pandas openpyxl
2. Run the script
   python Mobile_phone_Sales_Analyzer.py
3. Check output_folder for the generated Excel report
