# Sample projects by cenzil

Websites, automations and Excel files you can try.

**See everything here: https://cnzl32.github.io/portfolio/**

| Project | What it does | Files |
|---|---|---|
| Bike repair shop website | Visitors choose repairs and see the price and the day their bike will be ready | [Open the website](https://cnzl32.github.io/portfolio/website/index.html), [code](website/index.html) |
| PDF invoices to Excel | Reads a folder of PDF invoices, writes one Excel list and marks duplicates, wrong totals and unreadable files | [Script](invoice_automation/invoices_to_excel.py), [sample invoices](invoice_automation/sample_invoices), [result](invoice_automation/Invoices_Result.xlsx) |
| Customer list cleaning | Turns 136 messy rows into 122 clean ones, with a log of every change | [Excel file](files/Data_Cleaning_Demo.xlsx) |
| Small business system | Connects customers, jobs, invoices and stock with a dashboard, using formulas without macros | [English](files/Business_System_Demo.xlsx), [German](files/Business_System_Demo_German.xlsx) |

## Run the invoice automation

You need Python 3.

```
pip install pdfplumber openpyxl
python invoice_automation/invoices_to_excel.py invoice_automation/sample_invoices result.xlsx
```

It was built for the three sample layouts. Other layouts may need small changes.

## Good to know

- All companies, people and numbers are made up.
- The projects were built with AI-assisted tools and tested before they were added here.
