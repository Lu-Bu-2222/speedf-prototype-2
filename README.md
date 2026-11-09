# FriendlyFill Beta

Fill Word, Excel, PDF, and PowerPoint files from an Excel workbook. Placeholders such as `$TOTAL` map to a cell, an Excel formula, or a filter-and-sum query.

Finished files are saved in `Documents\Friendlyfill Creations`.

## Download and run

1. On the GitHub release **FriendlyFill-Beta**, download the source zip and unzip it.
2. Double-click `FriendlyFill-Beta.bat`.

The first launch opens a terminal and installs Python 3.12 if it is missing, then installs the packages in `requirements.txt`. The FriendlyFill window opens when that finishes. Later launches skip the install and open the app.

Excel, Word, and PowerPoint need to be installed for previews, Excel formulas, and PDF export from Office templates.

## Jobs

- **Excel to Word** replaces `$tags` in a `.docx`
- **Excel to Excel** writes mapped values into cells
- **Excel to PDF** fills a PDF, or prints a Word or Excel template to PDF
- **Excel to Slides** replaces `$tags` in a `.pptx`

Formula mappings are calculated by Excel, so worksheet functions such as `SUMIF`, `XLOOKUP`, `FILTER`, and `PMT` work the same way they do in a cell.
