"""
Excel Report Generator - Create professional reports with charts
Automatically generate formatted Excel reports from raw data

Author: Leo
GitHub: https://github.com/leoliu000-AI-L/excel-report-demo
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
from typing import Dict, List, Optional, Tuple
import json
import os
import logging

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


class ExcelReportGenerator:
    """Professional Excel report generator with charts and formatting"""
    
    def __init__(self, output_dir: str = "reports"):
        self.output_dir = output_dir
        os.makedirs(output_dir, exist_ok=True)
        self.workbook = Workbook()
        self.default_sheet = self.workbook.active
        self.default_sheet.title = "Summary"
        
        # Define styles
        self.header_font = Font(name='Calibri', bold=True, size=12, color='FFFFFF')
        self.header_fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
        self.header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        
        self.subheader_font = Font(name='Calibri', bold=True, size=11, color='1F3864')
        self.subheader_fill = PatternFill(start_color='D6E4F0', end_color='D6E4F0', fill_type='solid')
        
        self.data_font = Font(name='Calibri', size=10)
        self.data_alignment = Alignment(horizontal='left', vertical='center')
        
        self.number_format = '#,##0.00'
        self.date_format = 'YYYY-MM-DD'
        self.currency_format = '$#,##0.00'
        self.percent_format = '0.0%'
        
        self.border = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )
    
    def create_summary_sheet(self, data: Dict):
        """Create summary dashboard sheet"""
        ws = self.workbook["Summary"]
        
        # Title
        ws.merge_cells('A1:H1')
        ws['A1'] = '📊 Business Report Dashboard'
        ws['A1'].font = Font(name='Calibri', bold=True, size=16, color='1F3864')
        ws['A1'].alignment = Alignment(horizontal='center')
        
        # Report date
        ws['A2'] = f'Generated: {datetime.now().strftime("%Y-%m-%d %H:%M")}'
        ws['A2'].font = Font(name='Calibri', size=10, color='808080')
        ws['A2'].alignment = Alignment(horizontal='center')
        
        # KPI Section
        ws['A4'] = 'Key Performance Indicators'
        ws['A4'].font = self.subheader_font
        ws['A4'].fill = self.subheader_fill
        # Don't merge to avoid conflicts
        # ws.merge_cells('A4:H4')
        
        # Sample KPIs
        kpis = [
            ('Total Revenue', '$125,430', '↑ 12.5%'),
            ('Total Customers', '1,234', '↑ 8.2%'),
            ('Average Order Value', '$101.63', '↑ 3.1%'),
            ('Conversion Rate', '4.2%', '↑ 0.8%'),
            ('Customer Satisfaction', '4.7/5', '↑ 0.2'),
        ]
        
        for i, (label, value, change) in enumerate(kpis):
            row = 5 + i
            ws[f'A{row}'] = label
            ws[f'A{row}'].font = Font(name='Calibri', size=10, bold=True)
            ws[f'B{row}'] = value
            ws[f'B{row}'].font = Font(name='Calibri', size=12, bold=True, color='2F5496')
            ws[f'C{row}'] = change
            ws[f'C{row}'].font = Font(name='Calibri', size=10, color='00B050')
        
        # Quick stats
        ws['E4'] = 'Quick Statistics'
        ws['E4'].font = self.subheader_font
        ws['E4'].fill = self.subheader_fill
        # Don't merge cells that already have content
        # ws.merge_cells('E4:H4')
        
        stats = [
            ('Active Projects', '12'),
            ('Pending Orders', '45'),
            ('Completed Tasks', '156'),
            ('Team Members', '8'),
        ]
        
        for i, (label, value) in enumerate(stats):
            row = 5 + i
            ws[f'E{row}'] = label
            ws[f'E{row}'].font = Font(name='Calibri', size=10)
            ws[f'F{row}'] = value
            ws[f'F{row}'].font = Font(name='Calibri', size=12, bold=True)
        
        # Adjust column widths
        for col in range(1, 9):
            ws.column_dimensions[get_column_letter(col)].width = 15
        
        return ws
    
    def create_sales_sheet(self, data: pd.DataFrame = None):
        """Create sales analysis sheet with charts"""
        ws = self.workbook.create_sheet("Sales Analysis")
        
        # Generate sample data if none provided
        if data is None:
            data = self._generate_sample_sales_data()
        
        # Write data
        ws['A1'] = 'Monthly Sales Report'
        ws['A1'].font = Font(name='Calibri', bold=True, size=14, color='1F3864')
        ws.merge_cells('A1:F1')
        
        # Headers
        headers = ['Month', 'Revenue', 'Orders', 'Customers', 'Avg Order', 'Growth %']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = self.header_font
            cell.fill = self.header_fill
            cell.alignment = self.header_alignment
            cell.border = self.border
        
        # Data rows
        for row_idx, row_data in enumerate(data.values, 4):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.font = self.data_font
                cell.border = self.border
                
                # Format numbers
                if col_idx == 2:  # Revenue
                    cell.number_format = self.currency_format
                elif col_idx == 5:  # Avg Order
                    cell.number_format = self.currency_format
                elif col_idx == 6:  # Growth
                    cell.number_format = self.percent_format
        
        # Add chart - Revenue trend
        chart = BarChart()
        chart.type = "col"
        chart.title = "Monthly Revenue"
        chart.y_axis.title = "Revenue ($)"
        chart.x_axis.title = "Month"
        chart.style = 10
        
        data_ref = Reference(ws, min_col=2, min_row=3, max_row=3+len(data), max_col=2)
        cats_ref = Reference(ws, min_col=1, min_row=4, max_row=3+len(data))
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.shape = 4
        
        ws.add_chart(chart, "H3")
        
        # Add chart - Orders trend
        chart2 = LineChart()
        chart2.title = "Monthly Orders"
        chart2.y_axis.title = "Number of Orders"
        chart2.style = 10
        
        data_ref2 = Reference(ws, min_col=3, min_row=3, max_row=3+len(data), max_col=3)
        chart2.add_data(data_ref2, titles_from_data=True)
        chart2.set_categories(cats_ref)
        
        ws.add_chart(chart2, "H18")
        
        # Adjust column widths
        for col in range(1, 7):
            ws.column_dimensions[get_column_letter(col)].width = 15
        
        return ws
    
    def create_products_sheet(self, data: pd.DataFrame = None):
        """Create product analysis sheet"""
        ws = self.workbook.create_sheet("Product Analysis")
        
        if data is None:
            data = self._generate_sample_product_data()
        
        # Title
        ws['A1'] = 'Product Performance Analysis'
        ws['A1'].font = Font(name='Calibri', bold=True, size=14, color='1F3864')
        ws.merge_cells('A1:G1')
        
        # Headers
        headers = ['Product', 'Category', 'Sales', 'Revenue', 'Profit', 'Margin %', 'Stock']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = self.header_font
            cell.fill = self.header_fill
            cell.alignment = self.header_alignment
            cell.border = self.border
        
        # Data rows
        for row_idx, row_data in enumerate(data.values, 4):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.font = self.data_font
                cell.border = self.border
                
                # Format numbers
                if col_idx in [4, 5]:  # Revenue, Profit
                    cell.number_format = self.currency_format
                elif col_idx == 6:  # Margin
                    cell.number_format = self.percent_format
        
        # Add pie chart - Sales by category
        pie = PieChart()
        pie.title = "Sales by Category"
        pie.style = 10
        
        # Aggregate data for pie chart
        cat_data = data.groupby('Category')['Sales'].sum().reset_index()
        start_row = len(data) + 6
        
        ws.cell(row=start_row, column=1, value='Category').font = self.header_font
        ws.cell(row=start_row, column=2, value='Sales').font = self.header_font
        
        for i, (_, row) in enumerate(cat_data.iterrows()):
            ws.cell(row=start_row+1+i, column=1, value=row['Category'])
            ws.cell(row=start_row+1+i, column=2, value=row['Sales'])
        
        data_ref = Reference(ws, min_col=2, min_row=start_row, max_row=start_row+len(cat_data))
        cats_ref = Reference(ws, min_col=1, min_row=start_row+1, max_row=start_row+len(cat_data))
        pie.add_data(data_ref, titles_from_data=True)
        pie.set_categories(cats_ref)
        pie.dataLabels = DataLabelList()
        pie.dataLabels.showPercent = True
        
        ws.add_chart(pie, "I3")
        
        # Adjust column widths
        for col in range(1, 8):
            ws.column_dimensions[get_column_letter(col)].width = 15
        
        return ws
    
    def create_customers_sheet(self, data: pd.DataFrame = None):
        """Create customer analysis sheet"""
        ws = self.workbook.create_sheet("Customer Analysis")
        
        if data is None:
            data = self._generate_sample_customer_data()
        
        # Title
        ws['A1'] = 'Customer Segmentation Analysis'
        ws['A1'].font = Font(name='Calibri', bold=True, size=14, color='1F3864')
        ws.merge_cells('A1:F1')
        
        # Headers
        headers = ['Segment', 'Customers', 'Revenue', 'Avg Order', 'Retention %', 'Lifetime Value']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = self.header_font
            cell.fill = self.header_fill
            cell.alignment = self.header_alignment
            cell.border = self.border
        
        # Data rows
        for row_idx, row_data in enumerate(data.values, 4):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.font = self.data_font
                cell.border = self.border
                
                # Format numbers
                if col_idx == 3:  # Revenue
                    cell.number_format = self.currency_format
                elif col_idx == 4:  # Avg Order
                    cell.number_format = self.currency_format
                elif col_idx == 5:  # Retention
                    cell.number_format = self.percent_format
                elif col_idx == 6:  # Lifetime Value
                    cell.number_format = self.currency_format
        
        # Add bar chart - Revenue by segment
        chart = BarChart()
        chart.type = "col"
        chart.title = "Revenue by Customer Segment"
        chart.y_axis.title = "Revenue ($)"
        chart.style = 10
        
        data_ref = Reference(ws, min_col=3, min_row=3, max_row=3+len(data), max_col=3)
        cats_ref = Reference(ws, min_col=1, min_row=4, max_row=3+len(data))
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        
        ws.add_chart(chart, "H3")
        
        # Adjust column widths
        for col in range(1, 7):
            ws.column_dimensions[get_column_letter(col)].width = 18
        
        return ws
    
    def _generate_sample_sales_data(self) -> pd.DataFrame:
        """Generate sample sales data"""
        months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
        data = {
            'Month': months,
            'Revenue': [45000, 52000, 48000, 61000, 55000, 67000, 72000, 69000, 78000, 82000, 91000, 95000],
            'Orders': [450, 520, 480, 610, 550, 670, 720, 690, 780, 820, 910, 950],
            'Customers': [380, 450, 420, 530, 480, 590, 630, 610, 690, 720, 800, 840],
        }
        df = pd.DataFrame(data)
        df['Avg Order'] = df['Revenue'] / df['Orders']
        df['Growth %'] = df['Revenue'].pct_change().fillna(0)
        return df
    
    def _generate_sample_product_data(self) -> pd.DataFrame:
        """Generate sample product data"""
        products = {
            'Product': ['Laptop Pro', 'Phone X', 'Tablet Air', 'Monitor 4K', 'Keyboard RGB',
                       'Mouse Wireless', 'Headphones', 'Camera DSLR', 'Printer Laser', 'SSD 1TB'],
            'Category': ['Electronics', 'Electronics', 'Electronics', 'Electronics', 'Accessories',
                        'Accessories', 'Accessories', 'Electronics', 'Electronics', 'Components'],
            'Sales': [1200, 2500, 800, 600, 1500, 2000, 1800, 300, 400, 900],
            'Revenue': [1440000, 1875000, 480000, 360000, 75000, 100000, 180000, 180000, 120000, 90000],
        }
        df = pd.DataFrame(products)
        df['Profit'] = df['Revenue'] * np.random.uniform(0.15, 0.35, len(df))
        df['Margin %'] = df['Profit'] / df['Revenue']
        df['Stock'] = np.random.randint(10, 200, len(df))
        return df
    
    def _generate_sample_customer_data(self) -> pd.DataFrame:
        """Generate sample customer data"""
        segments = {
            'Segment': ['VIP', 'Loyal', 'Regular', 'New', 'At Risk', 'Lost'],
            'Customers': [50, 200, 500, 300, 100, 84],
            'Revenue': [250000, 400000, 350000, 75000, 50000, 10000],
            'Avg Order': [500, 200, 70, 25, 50, 12],
        }
        df = pd.DataFrame(segments)
        df['Retention %'] = [0.95, 0.85, 0.70, 0.40, 0.25, 0.10]
        df['Lifetime Value'] = df['Revenue'] / df['Customers'] * (1 / (1 - df['Retention %']))
        return df
    
    def generate_report(self, filename: str = None) -> str:
        """Generate complete Excel report"""
        if filename is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"business_report_{timestamp}.xlsx"
        
        filepath = os.path.join(self.output_dir, filename)
        
        print("📊 Generating Excel Report...")
        print("=" * 50)
        
        # Create all sheets
        print("Creating Summary Dashboard...")
        self.create_summary_sheet({})
        
        print("Creating Sales Analysis...")
        self.create_sales_sheet()
        
        print("Creating Product Analysis...")
        self.create_products_sheet()
        
        print("Creating Customer Analysis...")
        self.create_customers_sheet()
        
        # Save workbook
        self.workbook.save(filepath)
        
        print(f"\n✅ Report saved to: {filepath}")
        print(f"📁 File size: {os.path.getsize(filepath) / 1024:.1f} KB")
        print(f"📄 Sheets: {len(self.workbook.sheetnames)}")
        print(f"📈 Charts: 4")
        
        return filepath


def main():
    """Run the report generator demo"""
    print("📊 Excel Report Generator Demo")
    print("=" * 50)
    
    # Create report generator
    generator = ExcelReportGenerator(output_dir="excel_reports")
    
    # Generate report
    report_path = generator.generate_report()
    
    print("\n📋 Report Contents:")
    print("  1. Summary Dashboard - KPIs and quick stats")
    print("  2. Sales Analysis - Monthly trends with bar/line charts")
    print("  3. Product Analysis - Performance with pie chart")
    print("  4. Customer Analysis - Segmentation with bar chart")
    
    print("\n💡 Use Cases:")
    print("  - Monthly business reviews")
    print("  - Investor presentations")
    print("  - Sales team reports")
    print("  - Product performance tracking")
    
    print("\n✅ Demo complete!")


if __name__ == "__main__":
    main()
