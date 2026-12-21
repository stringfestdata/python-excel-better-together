# Python in Excel: Better Together with Native Excel Features

George Mount, Stringfest Analytics. January 28, 2027. Noon to 12:45 p.m. EST.

## 00–02 minutes / Slide 1 / Welcome and book introduction

- Welcome the group. I’m George Mount, founder of Stringfest Analytics and author of Python in Excel for Data Analytics.
- Today we’ll build a report someone else can change without asking you to rewrite a Python cell. I teach this in Chapter 10 of my book. You can try every exercise with the files here.
- Ask for a familiar report that people keep sending back for one small change. Keep examples general.
- Have Starter.xlsx and Demo.html open. The recording audience can pause after each control change.

### Sources

- https://www.eventbrite.com/e/python-in-excel-better-together-with-native-excel-features-tickets-2000474732777
- https://www.oreilly.com/library/view/python-in-excel/9781806696352/Chapter_10.xhtml
- Packt cover and Stringfest Analytics wordmark supplied by George Mount.
- https://stringfestanalytics.com/pyxlda/

## 02–05 minutes / Slide 2 / Opening vote

- Take a quick vote in chat. What would the owner pick? What about the person making the staffing schedule?
- Use median sales for a typical day in this exercise. Keep the vote visible for the reveal.
- Open Source briefly. Show that a row is one store on one date. Sales are fictional and cover every calendar day.

### Sources

- sales.csv, records 1–112. Starter.xlsx, Source!B6:D118.
- https://stringfestanalytics.com/pyxlda/

## 05–08 minutes / Slide 3 / The three layers

- Preview the two yellow inputs. Invite someone to request a different time window.
- A worksheet formula can calculate a mean too. The reason to use Python here is to reuse the same data and switch calculations without rewriting the report.
- Show where Formulas, Insert Python lives. Enter code inside a Python cell, use Ctrl+Enter, then check the output type.

### Sources

- https://www.oreilly.com/library/view/python-in-excel/9781806696352/Chapter_10.xhtml
- https://stringfestanalytics.com/here-are-some-excel-features-you-should-know-to-get-the-most-of-python-in-excel/
- https://support.microsoft.com/en-gb/excel/python/python-in-excel-keyboard-shortcuts
- https://stringfestanalytics.com/pyxlda/

## 08–18 minutes / Slide 4 / Power Query into Python

- Open Starter.xlsx. Import sales.csv with Data, From Text/CSV, Transform Data. Name the query SalesFeed. Check Date, Store and Sales.
- Use Close & Load To and Only Create Connection. Show the query in the pane. Run block 1 at Bridge!B8 as a Python object.
- Run block 2 at B12 as Excel Value. Read 112, 4, 28 and $115,175. Compare F8 and F11 on Source. An equal count could still hide a duplicate and a missing day.
- If the CSV is unavailable, switch to Solution.xlsx. Its connection reads the embedded Snapshot table.
- The workbook uses its own Snapshot table. If Excel asks about a connection, explain what SalesFeed reads. Anyone who cannot run the connection can use Demo.html.
- This is the Power Query example from Chapter 10 applied to our four stores. Point out how little Python the connection needs.

### Sources

- https://stringfestanalytics.com/python-in-excel-data-model-alternative/
- https://support.microsoft.com/en-au/excel/python/use-power-query-to-import-data-for-python-in-excel
- Solution.xlsx, Bridge!B8:E12 and Source!F8:F11.
- https://www.oreilly.com/library/view/python-in-excel/9781806696352/Chapter_10.xhtml
- Demo.html, Power Query, block 2.
- https://stringfestanalytics.com/pyxlda/

## 18–22 minutes / Slide 5 / From rows to dates

- Ask what rolling(7) would mean on the original rows. Group by date and sum the four stores first.
- Show January 1 on Source and count the four stores. With seven original rows we would stop three stores into January 2. We need 28 rows for a full week.
- Point to groupby, sum and sort_index in block 3. The first rolling average appears only when the full window is available.

### Sources

- https://stringfestanalytics.com/python-in-excel-how-to-create-moving-averages/
- sales.csv, Jan 1–28, 2027. Solution.xlsx, Trend!B6 and B9.
- https://stringfestanalytics.com/pyxlda/

## 22–28 minutes / Slide 6 / Moving average demo

- On Trend, show B6. Run block 3 in B9 as Excel Value. Explain why the first six dates lack a seven-day result.
- Switch from 7 to 14. January 22–28 excludes the spike and averages $4,033.57. January 15–28 includes it and averages $4,408.93.
- Try 3 days and restore 7. A gap in the calendar would change the meaning of a row window.
- Chapter 10 shows how to pass a cell into a plot. If you want to predict next week’s sales, Chapter 7 covers forecasting. The red line here only summarizes days that already happened.

### Sources

- https://stringfestanalytics.com/python-in-excel-how-to-create-moving-averages/
- sales.csv, Jan 1–28, 2027. Solution.xlsx, Trend!B6 and B9.
- https://www.oreilly.com/library/view/python-in-excel/9781806696352/Chapter_10.xhtml
- Demo.html, Moving average, seven days.
- https://stringfestanalytics.com/pyxlda/

## 28–33 minutes / Slide 7 / Build the dropdown

- Open Report. Show Methods in B19:C23. In G20 enter =SORT(Methods[Measure]). Set C5 to Data Validation, List, =$G$20#.
- Explain the # after G20. It follows the full spill as the Methods table grows. Show that the user sees a familiar label while pandas receives a method name.
- Use the supplied XLOOKUP in C6. Choose Total sales, then inspect the word sum. Use block 4 at B10 as Excel Value.

### Sources

- https://stringfestanalytics.com/here-are-some-excel-features-you-should-know-to-get-the-most-of-python-in-excel/
- https://www.oreilly.com/library/view/python-in-excel/9781806696352/Chapter_10.xhtml
- Solution.xlsx, Report!C5:C6, B9:C13 and B19:G23.
- Demo.html, Store report, the three Excel formulas.
- https://stringfestanalytics.com/pyxlda/

## 33–36 minutes / Slide 8 / Chart the result

- Select B9:C13 and insert a clustered column chart. Move it beside the output. Choose Median day and let the bars rescale.
- The array has four stores and two columns. If a fifth store arrives the chart source needs to expand.
- Explain that the slide shows the offline demo. The column chart in the workbook is an ordinary Excel chart. The values come from Python.
- If you want to add a fifth measure, type Slowest day and min in the row under Methods. This is the sort of change the dynamic measures section of Chapter 10 prepares you to make.

### Sources

- https://stringfestanalytics.com/here-are-some-excel-features-you-should-know-to-get-the-most-of-python-in-excel/
- https://www.oreilly.com/library/view/python-in-excel/9781806696352/Chapter_10.xhtml
- Solution.xlsx, Report!C5:C6, B9:C13 and B19:G23.
- Demo.html, Store report, Median day.
- https://stringfestanalytics.com/pyxlda/

## 36–38 minutes / Slide 9 / The store comparison

- Return to the opening vote. Ask who would keep their original measure.
- The Downtown median is $980. Lakewood’s is $1,117.50. The one-day peak changes total sales much more than the middle of the distribution.
- We can flag the unusual day. We would need evidence before explaining why it happened or using dollars as a staffing rule.

### Sources

- sales.csv, grouped by Store. Solution.xlsx, Report!B10:C13 for Total sales, Median day and Best day.
- https://stringfestanalytics.com/pyxlda/

## 38–42 minutes / Slide 10 / Copilot review

- Give the audience ten seconds to find the mistake before showing the review prompt in Demo.html. Copilot is optional.
- The line averages seven store records. Require one daily total first, then a full seven-day window. January 7 should show $3,777.14.
- Ask which input the proposed code reads. It should use B6 and keep the calculation in Python. Ask a volunteer how they would test a missing date.
- If checking the code with Copilot is what interested you today, Chapter 11 goes further into how to work with an AI assistant.

### Sources

- sales.csv, rows 2–29. Trend!B6 and B9.
- https://stringfestanalytics.com/python-in-excel-how-to-create-moving-averages/
- Demo.html, Copilot review.
- https://stringfestanalytics.com/pyxlda/

## 42–45 minutes / Slide 11 / Book and questions

- Answer one or two questions. For a recording, answer the two backup questions in the presenter guide.
- If you want to build this with a report you already own, start with Chapter 10 of Python in Excel for Data Analytics. The link and QR code take you to my book page, where you can choose a paperback or ebook.
- Pause on the cover so people can scan the code. Mention the workshop link in the notes for teams that want to bring a real workbook.
- Close by asking which one control would save the most back-and-forth.

### Sources

- https://stringfestanalytics.com/pyxlda/
- https://stringfestanalytics.com/modern-data-analytics-in-excel-workshops/
- https://www.oreilly.com/library/view/python-in-excel/9781806696352/Chapter_10.xhtml
