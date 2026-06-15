# STATCAL ONLINE - Multi-Panel Mean Bar Visualizer

A Python Streamlit application for creating publication-ready mean bar charts from panel datasets.

## Features

- Upload Excel files (`.xlsx`, `.xls`)
- Link to training/sample data
- Select numeric variables flexibly
- Calculate descriptive statistics: minimum, maximum, mean, and standard deviation
- Create multi-panel mean bar charts by numeric variable
- Split bars by categorical variables such as Company or Year
- Add error bars: standard deviation, standard error, or 95% confidence interval
- Customize bar colors, chart background, fonts, labels, figure size, and legend
- Export high-resolution PNG files with 300, 600, 900, 1200, or 1500 DPI
- Export descriptive tables and chart data to Excel

## Run

```bash
pip install -r requirements.txt
python -m streamlit run main.py
```
