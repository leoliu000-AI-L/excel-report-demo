# Excel Report Generator

A professional Excel report generator that creates beautiful, formatted reports with charts, multiple sheets, and automated data analysis.

## 🎯 Problem Solved

Creating Excel reports manually is time-consuming and error-prone:
- Copy-pasting data between sheets
- Formatting headers and numbers
- Creating charts manually
- Updating reports every week/month

This tool automates everything.

## 🚀 Features

### Professional Formatting
- **Styled headers** with custom colors and fonts
- **Number formatting** for currency, percentages, dates
- **Cell borders** and alignment
- **Column auto-sizing** for readability

### Automated Charts
- **Bar charts** for comparisons
- **Line charts** for trends
- **Pie charts** for distributions
- **Multiple charts** per sheet

### Multiple Sheets
- **Summary Dashboard** — KPIs and quick stats
- **Sales Analysis** — Monthly trends and growth
- **Product Analysis** — Performance metrics
- **Customer Analysis** — Segmentation data

### Data Processing
- **Auto-aggregation** of raw data
- **Statistical calculations** (growth, averages, margins)
- **Sample data generation** for demos

## 📁 Project Structure

```
excel-report-demo/
├── excel_report_generator.py  # Main report generator
├── requirements.txt           # Python dependencies
├── excel_reports/             # Output directory
│   └── business_report_*.xlsx # Generated reports
└── README.md                  # This file
```

## ⚡ Quick Start

```bash
# Clone and setup
git clone https://github.com/leoliu000-AI-L/excel-report-demo.git
cd excel-report-demo
pip install -r requirements.txt

# Generate demo report
python excel_report_generator.py
```

## 📊 Sample Output

### Generated Report Structure
```
business_report_20260419_101234.xlsx
├── Summary (Dashboard)
│   ├── KPIs: Revenue, Customers, AOV, Conversion, Satisfaction
│   └── Quick Stats: Projects, Orders, Tasks, Team
├── Sales Analysis
│   ├── Monthly data table
│   ├── Bar chart: Revenue trend
│   └── Line chart: Orders trend
├── Product Analysis
│   ├── Product performance table
│   └── Pie chart: Sales by category
└── Customer Analysis
    ├── Segmentation table
    └── Bar chart: Revenue by segment
```

### Console Output
```
📊 Excel Report Generator Demo
==================================================
📊 Generating Excel Report...
==================================================
Creating Summary Dashboard...
Creating Sales Analysis...
Creating Product Analysis...
Creating Customer Analysis...

✅ Report saved to: excel_reports/business_report_20260419_101234.xlsx
📁 File size: 45.2 KB
📄 Sheets: 4
📈 Charts: 4

📋 Report Contents:
  1. Summary Dashboard - KPIs and quick stats
  2. Sales Analysis - Monthly trends with bar/line charts
  3. Product Analysis - Performance with pie chart
  4. Customer Analysis - Segmentation with bar chart

💡 Use Cases:
  - Monthly business reviews
  - Investor presentations
  - Sales team reports
  - Product performance tracking

✅ Demo complete!
```

## 🔧 Use Cases

### 1. Monthly Business Reports
```python
# Generate monthly report automatically
generator = ExcelReportGenerator()
generator.create_sales_sheet(monthly_data)
generator.create_summary_sheet(kpis)
generator.generate_report("monthly_report_jan2024.xlsx")
```

### 2. Investor Presentations
```python
# Create investor-ready reports
generator = ExcelReportGenerator()
generator.create_summary_sheet({
    'revenue': 1250000,
    'growth': 0.15,
    'customers': 5000
})
generator.generate_report("investor_q1_2024.xlsx")
```

### 3. Sales Team Reports
```python
# Generate individual sales reports
for salesperson in sales_team:
    generator = ExcelReportGenerator()
    generator.create_sales_sheet(salesperson.data)
    generator.generate_report(f"report_{salesperson.name}.xlsx")
```

### 4. Product Performance Tracking
```python
# Track product metrics over time
generator = ExcelReportGenerator()
generator.create_products_sheet(product_data)
generator.generate_report("product_performance.xlsx")
```

## 💡 Customization

### Add custom chart types:
```python
from openpyxl.chart import ScatterChart, RadarChart

# Create scatter plot
chart = ScatterChart()
chart.title = "Revenue vs Marketing Spend"
# ... add data and styling
ws.add_chart(chart, "H10")
```

### Custom formatting:
```python
# Define custom styles
header_fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')
header_font = Font(name='Arial', bold=True, size=14, color='FFFFFF')

# Apply to cells
cell.fill = header_fill
cell.font = header_font
```

### Add more sheets:
```python
# Create custom sheet
ws = generator.workbook.create_sheet("Custom Analysis")
ws['A1'] = 'Custom Report'
# ... add your data and formatting
```

## 📈 Performance

- Generates 4-sheet report in < 2 seconds
- Handles 10,000+ rows per sheet
- File size typically 20-100 KB
- Compatible with Excel 2016+

## 🛠️ Tech Stack

- **Pandas** — Data processing
- **OpenPyXL** — Excel file generation
- **NumPy** — Numerical operations

## 🤝 Need Excel Automation Help?

I can help with:
- Custom Excel report templates
- Automated report generation
- Data visualization in Excel
- Excel formula automation

**Contact me on [Upwork](https://www.upwork.com)** or open an issue on GitHub.

---

*Built with ❤️ by Leo*
