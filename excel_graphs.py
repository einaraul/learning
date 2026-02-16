"""
Excel Graph Creation with Python
==================================
This script demonstrates how to create beautiful graphs in Excel using Python.
Uses openpyxl and xlsxwriter libraries for Excel chart creation.

Requirements:
    pip install openpyxl xlsxwriter pandas matplotlib

Author: Claude
Date: 2026-02-16
"""

import xlsxwriter
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, ScatterChart, Reference, Series
from openpyxl.chart.marker import Marker
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties
import pandas as pd
from datetime import datetime, timedelta


def create_line_chart_openpyxl():
    """
    Create an Excel file with a line chart using openpyxl.
    Perfect for showing trends over time.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales Trend"

    # Sample data - Monthly sales
    data = [
        ["Month", "Product A", "Product B", "Product C"],
        ["Jan", 1200, 900, 1500],
        ["Feb", 1400, 1100, 1600],
        ["Mar", 1100, 1300, 1400],
        ["Apr", 1600, 1200, 1800],
        ["May", 1800, 1400, 2000],
        ["Jun", 2000, 1600, 2200],
    ]

    # Write data to worksheet
    for row in data:
        ws.append(row)

    # Create line chart
    chart = LineChart()
    chart.title = "Monthly Sales Trend"
    chart.style = 13  # Use a predefined style
    chart.y_axis.title = "Sales ($)"
    chart.x_axis.title = "Month"
    chart.height = 10  # Chart height in cm
    chart.width = 20   # Chart width in cm

    # Add data to chart
    data_ref = Reference(ws, min_col=2, min_row=1, max_col=4, max_row=7)
    cats = Reference(ws, min_col=1, min_row=2, max_row=7)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)

    # Add chart to worksheet
    ws.add_chart(chart, "A9")

    wb.save("line_chart_example.xlsx")
    print("✓ Created line_chart_example.xlsx")


def create_bar_chart_openpyxl():
    """
    Create an Excel file with a bar chart using openpyxl.
    Great for comparing values across categories.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Regional Performance"

    # Sample data - Regional sales
    data = [
        ["Region", "Q1", "Q2", "Q3", "Q4"],
        ["North", 45000, 52000, 48000, 61000],
        ["South", 38000, 42000, 45000, 51000],
        ["East", 41000, 39000, 44000, 48000],
        ["West", 52000, 58000, 61000, 68000],
    ]

    for row in data:
        ws.append(row)

    # Create bar chart
    chart = BarChart()
    chart.type = "col"  # Column chart (vertical bars)
    chart.title = "Quarterly Regional Sales Performance"
    chart.y_axis.title = "Revenue ($)"
    chart.x_axis.title = "Region"
    chart.height = 12
    chart.width = 20
    chart.style = 10

    data_ref = Reference(ws, min_col=2, min_row=1, max_col=5, max_row=5)
    cats = Reference(ws, min_col=1, min_row=2, max_row=5)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)

    ws.add_chart(chart, "A8")

    wb.save("bar_chart_example.xlsx")
    print("✓ Created bar_chart_example.xlsx")


def create_pie_chart_openpyxl():
    """
    Create an Excel file with a pie chart using openpyxl.
    Perfect for showing percentage distribution.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Market Share"

    # Sample data - Market share
    data = [
        ["Company", "Market Share (%)"],
        ["Company A", 35],
        ["Company B", 25],
        ["Company C", 20],
        ["Company D", 12],
        ["Others", 8],
    ]

    for row in data:
        ws.append(row)

    # Create pie chart
    chart = PieChart()
    chart.title = "Market Share Distribution"
    chart.height = 12
    chart.width = 18

    labels = Reference(ws, min_col=1, min_row=2, max_row=6)
    data_ref = Reference(ws, min_col=2, min_row=1, max_row=6)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(labels)

    ws.add_chart(chart, "D2")

    wb.save("pie_chart_example.xlsx")
    print("✓ Created pie_chart_example.xlsx")


def create_scatter_chart_openpyxl():
    """
    Create an Excel file with a scatter chart using openpyxl.
    Ideal for showing correlation between two variables.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales vs Marketing"

    # Sample data - Marketing spend vs Sales
    data = [
        ["Marketing Spend ($)", "Sales ($)"],
        [5000, 45000],
        [7500, 52000],
        [10000, 61000],
        [12500, 68000],
        [15000, 75000],
        [17500, 82000],
        [20000, 89000],
        [22500, 95000],
    ]

    for row in data:
        ws.append(row)

    # Create scatter chart
    chart = ScatterChart()
    chart.title = "Marketing Spend vs Sales Correlation"
    chart.x_axis.title = "Marketing Spend ($)"
    chart.y_axis.title = "Sales ($)"
    chart.height = 12
    chart.width = 20
    chart.style = 13

    xvalues = Reference(ws, min_col=1, min_row=2, max_row=9)
    yvalues = Reference(ws, min_col=2, min_row=2, max_row=9)
    series = Series(yvalues, xvalues, title_from_data=False)

    # Add markers to make points visible
    series.marker = Marker('circle')
    series.graphicalProperties.line.noFill = True

    chart.series.append(series)

    ws.add_chart(chart, "D2")

    wb.save("scatter_chart_example.xlsx")
    print("✓ Created scatter_chart_example.xlsx")


def create_advanced_dashboard_xlsxwriter():
    """
    Create an advanced Excel dashboard with multiple chart types using xlsxwriter.
    This creates a professional-looking dashboard with various visualizations.
    """
    workbook = xlsxwriter.Workbook('dashboard_example.xlsx')
    worksheet = workbook.add_worksheet('Dashboard')

    # Add formats
    header_format = workbook.add_format({
        'bold': True,
        'bg_color': '#4472C4',
        'font_color': 'white',
        'border': 1
    })

    data_format = workbook.add_format({
        'border': 1,
        'num_format': '#,##0'
    })

    # Sample data for dashboard
    months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun']
    revenue = [125000, 142000, 138000, 156000, 168000, 175000]
    expenses = [95000, 102000, 98000, 108000, 115000, 120000]
    profit = [r - e for r, e in zip(revenue, expenses)]

    # Write data
    worksheet.write('A1', 'Month', header_format)
    worksheet.write('B1', 'Revenue', header_format)
    worksheet.write('C1', 'Expenses', header_format)
    worksheet.write('D1', 'Profit', header_format)

    for i, (m, r, e, p) in enumerate(zip(months, revenue, expenses, profit), start=2):
        worksheet.write(f'A{i}', m)
        worksheet.write(f'B{i}', r, data_format)
        worksheet.write(f'C{i}', e, data_format)
        worksheet.write(f'D{i}', p, data_format)

    # Create line chart for revenue trend
    line_chart = workbook.add_chart({'type': 'line'})
    line_chart.add_series({
        'name': 'Revenue',
        'categories': '=Dashboard!$A$2:$A$7',
        'values': '=Dashboard!$B$2:$B$7',
        'line': {'color': '#4472C4', 'width': 2.5},
        'marker': {'type': 'circle', 'size': 8, 'fill': {'color': '#4472C4'}}
    })
    line_chart.set_title({'name': 'Revenue Trend'})
    line_chart.set_x_axis({'name': 'Month'})
    line_chart.set_y_axis({'name': 'Amount ($)', 'num_format': '$#,##0'})
    line_chart.set_style(10)
    line_chart.set_size({'width': 480, 'height': 300})
    worksheet.insert_chart('F2', line_chart)

    # Create column chart for profit comparison
    column_chart = workbook.add_chart({'type': 'column'})
    column_chart.add_series({
        'name': 'Revenue',
        'categories': '=Dashboard!$A$2:$A$7',
        'values': '=Dashboard!$B$2:$B$7',
        'fill': {'color': '#70AD47'}
    })
    column_chart.add_series({
        'name': 'Expenses',
        'categories': '=Dashboard!$A$2:$A$7',
        'values': '=Dashboard!$C$2:$C$7',
        'fill': {'color': '#FFC000'}
    })
    column_chart.set_title({'name': 'Revenue vs Expenses'})
    column_chart.set_x_axis({'name': 'Month'})
    column_chart.set_y_axis({'name': 'Amount ($)', 'num_format': '$#,##0'})
    column_chart.set_style(11)
    column_chart.set_size({'width': 480, 'height': 300})
    worksheet.insert_chart('F18', column_chart)

    # Create area chart for profit
    area_chart = workbook.add_chart({'type': 'area'})
    area_chart.add_series({
        'name': 'Profit',
        'categories': '=Dashboard!$A$2:$A$7',
        'values': '=Dashboard!$D$2:$D$7',
        'fill': {'color': '#C55A11'}
    })
    area_chart.set_title({'name': 'Profit Growth'})
    area_chart.set_x_axis({'name': 'Month'})
    area_chart.set_y_axis({'name': 'Profit ($)', 'num_format': '$#,##0'})
    area_chart.set_style(13)
    area_chart.set_size({'width': 480, 'height': 300})
    worksheet.insert_chart('N2', area_chart)

    workbook.close()
    print("✓ Created dashboard_example.xlsx")


def create_combination_chart():
    """
    Create a combination chart (line + column) for comparing different metrics.
    """
    workbook = xlsxwriter.Workbook('combination_chart_example.xlsx')
    worksheet = workbook.add_worksheet()

    # Sample data
    headings = ['Product', 'Sales', 'Market Share (%)']
    data = [
        ['Product A', 85000, 28],
        ['Product B', 72000, 24],
        ['Product C', 65000, 21],
        ['Product D', 48000, 16],
        ['Product E', 33000, 11],
    ]

    worksheet.write_row('A1', headings)
    worksheet.write_column('A2', [d[0] for d in data])
    worksheet.write_column('B2', [d[1] for d in data])
    worksheet.write_column('C2', [d[2] for d in data])

    # Create a combination chart
    chart = workbook.add_chart({'type': 'column'})

    # Add column series for sales
    chart.add_series({
        'name': 'Sales',
        'categories': '=Sheet1!$A$2:$A$6',
        'values': '=Sheet1!$B$2:$B$6',
        'fill': {'color': '#4472C4'},
    })

    # Add line series for market share on secondary axis
    chart.add_series({
        'name': 'Market Share %',
        'categories': '=Sheet1!$A$2:$A$6',
        'values': '=Sheet1!$C$2:$C$6',
        'y2_axis': True,
        'line': {'color': '#ED7D31', 'width': 2.5},
        'marker': {'type': 'circle', 'size': 8}
    })

    chart.set_title({'name': 'Product Sales & Market Share'})
    chart.set_x_axis({'name': 'Products'})
    chart.set_y_axis({'name': 'Sales ($)', 'num_format': '$#,##0'})
    chart.set_y2_axis({'name': 'Market Share (%)'})
    chart.set_style(11)
    chart.set_size({'width': 600, 'height': 400})

    worksheet.insert_chart('E2', chart)

    workbook.close()
    print("✓ Created combination_chart_example.xlsx")


def create_all_examples():
    """
    Main function to create all example Excel files with graphs.
    """
    print("\n" + "="*60)
    print("Creating Excel Files with Beautiful Graphs")
    print("="*60 + "\n")

    try:
        create_line_chart_openpyxl()
        create_bar_chart_openpyxl()
        create_pie_chart_openpyxl()
        create_scatter_chart_openpyxl()
        create_advanced_dashboard_xlsxwriter()
        create_combination_chart()

        print("\n" + "="*60)
        print("✓ All Excel files created successfully!")
        print("="*60)
        print("\nFiles created:")
        print("  1. line_chart_example.xlsx       - Line chart for trends")
        print("  2. bar_chart_example.xlsx        - Bar chart for comparisons")
        print("  3. pie_chart_example.xlsx        - Pie chart for distributions")
        print("  4. scatter_chart_example.xlsx    - Scatter plot for correlations")
        print("  5. dashboard_example.xlsx        - Multi-chart dashboard")
        print("  6. combination_chart_example.xlsx - Combined line & column chart")
        print("\nOpen these files in Excel to view the charts!")

    except Exception as e:
        print(f"\n✗ Error: {e}")
        print("Make sure you have the required libraries installed:")
        print("  pip install openpyxl xlsxwriter pandas matplotlib")


if __name__ == "__main__":
    create_all_examples()
