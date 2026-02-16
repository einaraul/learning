"""
Simple Excel Chart Example
===========================
A minimal example to get started with Excel charts in Python.

Just run: python simple_excel_chart.py
"""

import xlsxwriter

# Create a new Excel file
workbook = xlsxwriter.Workbook('my_first_chart.xlsx')
worksheet = workbook.add_worksheet()

# Sample data - feel free to change these!
months = ['January', 'February', 'March', 'April', 'May', 'June']
sales = [15000, 18000, 22000, 19000, 25000, 28000]

# Write headers
worksheet.write('A1', 'Month')
worksheet.write('B1', 'Sales')

# Write data
for row, (month, sale) in enumerate(zip(months, sales), start=1):
    worksheet.write(row, 0, month)
    worksheet.write(row, 1, sale)

# Create a chart
chart = workbook.add_chart({'type': 'column'})

# Configure the chart with data
chart.add_series({
    'name': 'Monthly Sales',
    'categories': '=Sheet1!$A$2:$A$7',  # Month names
    'values': '=Sheet1!$B$2:$B$7',      # Sales values
    'fill': {'color': '#4472C4'},       # Blue color
})

# Add chart title and axis labels
chart.set_title({'name': 'Sales Performance 2026'})
chart.set_x_axis({'name': 'Month'})
chart.set_y_axis({'name': 'Sales ($)'})

# Set chart size
chart.set_size({'width': 600, 'height': 400})

# Insert chart into the worksheet
worksheet.insert_chart('D2', chart)

# Save the file
workbook.close()

print("✓ Success! Created 'my_first_chart.xlsx'")
print("Open it in Excel to see your chart!")
