# Python Excel Graphs Generator

This Python script demonstrates how to create beautiful, professional graphs in Excel using Python.

## Features

Creates 6 different types of Excel files with various chart types:

1. **Line Chart** - Perfect for showing trends over time (e.g., monthly sales)
2. **Bar Chart** - Great for comparing values across categories (e.g., regional performance)
3. **Pie Chart** - Ideal for showing percentage distributions (e.g., market share)
4. **Scatter Plot** - Shows correlation between two variables (e.g., marketing spend vs sales)
5. **Dashboard** - Multi-chart professional dashboard with revenue, expenses, and profit analysis
6. **Combination Chart** - Combined column and line chart on same graph with dual axes

## Installation

First, install the required Python libraries:

```bash
pip install -r requirements_excel.txt
```

Or install individually:

```bash
pip install openpyxl xlsxwriter pandas matplotlib
```

## Usage

Simply run the script:

```bash
python excel_graphs.py
```

This will create 6 Excel files in your current directory:
- `line_chart_example.xlsx`
- `bar_chart_example.xlsx`
- `pie_chart_example.xlsx`
- `scatter_chart_example.xlsx`
- `dashboard_example.xlsx`
- `combination_chart_example.xlsx`

## Customization

Each function in the script can be used independently. You can:

1. Modify the sample data to use your own data
2. Change chart titles, colors, and styles
3. Adjust chart dimensions (height and width)
4. Add more data series or categories

## Example: Creating Your Own Line Chart

```python
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference

wb = Workbook()
ws = wb.active

# Your data
data = [
    ["Month", "Sales"],
    ["Jan", 1200],
    ["Feb", 1400],
    ["Mar", 1600],
]

for row in data:
    ws.append(row)

# Create chart
chart = LineChart()
chart.title = "My Sales"
chart.y_axis.title = "Revenue"
chart.x_axis.title = "Month"

data_ref = Reference(ws, min_col=2, min_row=1, max_row=4)
cats = Reference(ws, min_col=1, min_row=2, max_row=4)
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats)

ws.add_chart(chart, "D2")
wb.save("my_chart.xlsx")
```

## Libraries Used

- **openpyxl**: Creates native Excel charts that are fully editable in Excel
- **xlsxwriter**: Alternative library with more styling options
- **pandas**: Data manipulation (optional, for more complex data handling)
- **matplotlib**: Python plotting library (optional, for creating chart images)

## Tips

- The charts created are native Excel charts, so they're fully editable in Excel
- You can change colors, fonts, and styles after opening in Excel
- The data remains in the same workbook, making it easy to update
- Charts automatically update when you change the underlying data in Excel

## Support

For more information on the libraries:
- openpyxl documentation: https://openpyxl.readthedocs.io/
- xlsxwriter documentation: https://xlsxwriter.readthedocs.io/

## License

Free to use and modify for your projects!
