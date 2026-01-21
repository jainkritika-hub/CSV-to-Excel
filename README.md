📊 Python Automation: CSV to Excel Sales Report
📌 What this project does

This project automates the process of creating a sales report.
It reads sales data from a CSV file, calculates totals, creates a product-wise summary with a grand total, and generates a formatted Excel report automatically.

🛠 Tools used

Python

pandas

openpyxl

📂 Project structure
automation_project/
├── input/
│   └── sales.csv
├── output/
│   └── sales_report.xlsx
├── main.py
└── README.md

📥 Input

The input file is a CSV file (sales.csv) containing:

order_id

product

price

quantity

📤 Output

The script generates an Excel file (sales_report.xlsx) with:

Sales Data sheet – full processed data

Summary sheet – product-wise totals and grand total

The summary sheet is formatted with bold headers and highlighted grand total.

▶️ How to run the project

Install dependencies:

pip install pandas openpyxl


Run the script:

python main.py


Check the output folder for the generated Excel report.

🎯 What I learned

Reading and processing CSV files using pandas

Creating new calculated columns

Using groupby for data aggregation

Writing multi-sheet Excel reports

Automating repetitive reporting tasks

👤 Author

Kritika Jain