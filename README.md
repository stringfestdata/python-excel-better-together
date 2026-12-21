# Python in Excel: Better Together with Native Excel Features

[Live webinar](https://www.eventbrite.com/e/python-in-excel-better-together-with-native-excel-features-tickets-2000474732777) · George Mount, Stringfest Analytics · January 28, 2027 · Noon–12:45 p.m. Eastern

Which store sold the most? Would you name the same store if a manager asked about a typical day? Use 28 days of fictional sales from four stores to see how one unusual day changes the answer. Then give a colleague two Excel controls to explore the results without editing Python.

## Learn the techniques behind the demos

In [**Python in Excel for Data Analytics**](https://stringfestanalytics.com/pyxlda/), George Mount shows how to build a report that a colleague can change from a worksheet. Start with Chapter 10 for Power Query, moving averages and dynamic measures. Chapter 11 takes you through working with an AI assistant. [Find the paperback or ebook](https://stringfestanalytics.com/pyxlda/).

## Follow along

**[Download the attendee ZIP](Python-in-Excel-attendee.zip)** and extract it before opening any files. On GitHub, use **Download raw file** on the ZIP page. Open the HTML files locally in a browser.

1. Start with the [illustrated, fillable demo notes](Attendee/Learner-notes.pdf). Open the [interactive demo](Attendee/Demo.html) beside Excel for copyable code and charts.
2. Work in a copy of [Starter.xlsx](Attendee/Starter.xlsx). Import [sales.csv](Attendee/sales.csv) with Power Query. Name the connection-only query `SalesFeed`. Build the Python cells in order on Bridge, Trend and Report. The [plain text code](Attendee/Code.txt) includes the Excel formulas.
3. Compare your results with [Solution.xlsx](Attendee/Solution.xlsx). On Trend, change B6 from 7 to 14 days. On Report, change C5 from Total sales to Median day. Which decision would each measure help you make?

The live build uses Excel for Microsoft 365 on Windows, internet access and Python in Excel. Look for **Formulas > Insert Python**. Copilot is optional. If you lack access or use Excel for the web, use the dropdowns in Demo.html to try both charts offline. The browser calculates the examples from an embedded copy of the data.

The completed workbook gets the same 112 rows through a Power Query connection to the `Snapshot` table on Source. This keeps it portable. If you move the CSV after building your own query, update the file path in Power Query. Keep Bridge ahead of Trend and Report so Python creates the shared DataFrame first.

If Excel shows a connection prompt, check that the solution's `SalesFeed` query reads the `Snapshot` table in this workbook. If you cannot run a connection, use the alternate line at the end of the exercises in Code.txt or follow along in Demo.html.

[![The interactive demo showing the seven-day average and the book cover](Instructor/Demo-preview.png)](https://stringfestanalytics.com/pyxlda/)

## Session plan

| Minutes | Slides | Activity |
|---|---|---|
| 00–08 | 1–3 | Vote on what “top store” means. Decide what Excel, Python and Power Query each do. |
| 08–18 | 4 | Import the sales file, inspect the DataFrame and check the counts and total. |
| 18–28 | 5–6 | Sum by day, then let an Excel dropdown control the moving average in a Python plot. |
| 28–38 | 7–9 | Build a dynamic list with SORT, look up the method with XLOOKUP and chart the Python results in Excel. Revisit the vote. |
| 38–45 | 10–11 | Review a seven-row calculation with Copilot, verify the first result by hand and take questions. |

## Rehearse or record

Open [START HERE.html](START%20HERE.html) locally from the full folder. Use the arrow keys to step through slides with timed notes. Share the slide show or the Excel window with the audience. The [attendee ZIP](Python-in-Excel-attendee.zip) keeps the rehearsal notes separate.

- [Editable slides with speaker notes](Instructor/Python%20in%20Excel.pptx) and [slides-only PDF](Instructor/Slides-only.pdf)
- [Two-page presenter guide](Instructor/Presenter-guide.pdf) with checkpoints, backup questions and recovery steps
- [Speaking notes](Instructor/Speaking-notes.md) and [recording description and chapter times](Instructor/Recording.md)

## Related reading

- [Chapter 10 of Python in Excel for Data Analytics](https://www.oreilly.com/library/view/python-in-excel/9781806696352/Chapter_10.xhtml) by George Mount covers integrating Python with native Excel features. See the [book resources](https://stringfestanalytics.com/pyxlda/) for more examples.
- [Using Power Query connections with Python](https://stringfestanalytics.com/python-in-excel-data-model-alternative/), [moving averages in Python in Excel](https://stringfestanalytics.com/python-in-excel-how-to-create-moving-averages/) and [Excel features for Python users](https://stringfestanalytics.com/here-are-some-excel-features-you-should-know-to-get-the-most-of-python-in-excel/) on Stringfest Analytics
- Microsoft’s [Power Query import instructions](https://support.microsoft.com/en-au/excel/python/use-power-query-to-import-data-for-python-in-excel), [spilled range operator guide](https://support.microsoft.com/en-us/excel/spilled-range-operator) and [Python in Excel shortcuts](https://support.microsoft.com/en-gb/excel/python/python-in-excel-keyboard-shortcuts)
- [Modern data analytics in Excel workshops for teams](https://stringfestanalytics.com/modern-data-analytics-in-excel-workshops/)
