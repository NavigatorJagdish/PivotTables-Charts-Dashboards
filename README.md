# Excel PivotTables, Charts and Dashboards

A fruit-sales analysis workbook with PivotTables, monthly trends, conditional formatting, a slicer and a dashboard exercise.

## Assignment files

- [Pivot Table & Charts (Answer Sheet).xlsx](Pivot%20Table%20%26%20Charts%20%28Answer%20Sheet%29.xlsx)
- [Pivot Table & Charts (Answer Sheet).docx](Pivot%20Table%20%26%20Charts%20%28Answer%20Sheet%29.docx)

## Work through the examples

1. Open DATA SET and select the five populated columns including headers. Confirm the Date values are dates and Sales and Quantity are numeric.
2. In Q2, put Region in Rows and Sales in Values, summarized by Sum. Apply a greater-than-400 conditional-format rule in Q3.
3. In Q5, group Date by Months and insert a PivotChart. Add Years when extending the dataset across multiple years.
4. In Q6, use the Product slicer. On Q8, check which PivotTables the slicer controls using Report Connections and refresh after updating the source.
5. In Q9, change the Values summary to Average. In Q10, group Apples and Oranges as Fruits.

## Verify the results

The 20 rows sum to 6,829 in sales, matching the saved dashboard total. Eight sales are above 400. The Python check also prints regional and monthly totals. Refresh the PivotTables in Excel desktop to verify the slicer against the same source.

Use the Python check to inspect the workbook from the command line.

~~~sh
python -m pip install -r requirements.txt
python check_workbook.py
~~~
