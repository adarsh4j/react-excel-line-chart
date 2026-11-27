# Chartly — Excel Line Chart

Chartly previews worksheets from an Excel workbook and creates an interactive
line chart in the browser. The workbook is processed locally and is not uploaded
to a server.

## Spreadsheet format

- Put column headers in the first row.
- Put categories such as dates or months in one column.
- Put one or more numeric data series in other columns.
- Include at least two rows of data.

After upload, Chartly automatically charts a usable worksheet and its detected
numeric series. Select **Adjust data** to open the optional preview, choose a
worksheet, label column, and series, then apply the changes. The chart toolbar
can download the result as an image. This app previews a chart in the browser;
it does not insert an embedded chart into or export a modified Excel workbook.

The dashboard includes a downloadable sample workbook if you want to try the
chart without preparing your own spreadsheet.

## Run locally

```sh
npm install
npm run dev
```

Built with React, SheetJS, ApexCharts, and Vite.
