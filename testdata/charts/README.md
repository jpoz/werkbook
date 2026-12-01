# Chart test files

Workbooks with charts that applications other than werkbook made. The tests
read each `.xlsx` file below this directory; a new file needs no change to a
test.

| Directory | Made by | State |
| --- | --- | --- |
| `libreoffice/` | LibreOffice 26.2 | 2 files |
| `excel/` | Microsoft Excel | No files yet |
| `google-sheets/` | Google Sheets | No files yet |

## What the tests do with each file

- `ooxml`, `TestXMLTreeRoundTripIsByteExact`: each XML part of the file is
  the same, byte for byte, after a parse and a write.
- `ooxml`, `TestChartPartKeepsTheSourceBytes` and
  `TestChartPartSetFunctions`: each chart part is read, and each Set function
  of `ChartPart` is done on it. The result must be well-formed, must have the
  child elements in the order of the chart schema, and must give the new
  setting in a new parse.
- `werkbook`, `TestChartCorpusReadAndSaveKeepsTheParts`: an open, a read of
  the charts and a save keep each chart part and each drawing part.
- `werkbook`, `TestFileChartEditIsWrittenToItsPartOnly`: a change to one
  chart changes one part of the saved file.

The tests cannot open a file in Excel. The order check is the nearest
automatic check for the "We found a problem with some content" message of
Excel, because a wrong order of elements is the usual cause of that message
for a chart part.

## How the files are made

1. Make the source workbooks. They have charts that werkbook made:

   ```
   go run ./scripts/chartfixtures -out /tmp/chart-src
   ```

2. Open each source workbook in the application and save it. The
   application writes the chart parts again in its own form.

   LibreOffice:

   ```
   cd /tmp/chart-src
   soffice --headless --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir lo basic.xlsx sheets.xlsx
   ```

   Excel (macOS, with the `wb-fixtures` repository beside this one). The
   script saves in place and moves a file that Excel does not open cleanly to
   `wb-fixtures/broken/`:

   ```
   ../wb-fixtures/bin/resave.sh /tmp/chart-src/basic.xlsx /tmp/chart-src/sheets.xlsx
   ```

3. Copy the result to the directory of the application.

A workbook with charts that the application made itself (not a save of a
werkbook chart) is also a good test file, because it has settings that
werkbook does not write: theme colours, combination charts, a secondary axis
and data labels, for example.

`.gitignore` ignores `*.xlsx` with an exception for this directory.
