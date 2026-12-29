# UK Additive Manufacturing Directory

A one-page supplier directory. The page reads `AM Company List.xlsx` in the
visitor's browser each time it loads, so updating the site means updating that file.

## Run it on your computer

Double-clicking `index.html` will not work: browsers only let a page read the
Excel file through a web server. Python 3 includes one.

1. Open Terminal and go to this folder. The easiest way is to type `cd ` (with a
   space), drag the folder from Finder into the window, and press Return.
2. Start the server:

   ```bash
   python3 -m http.server 8000
   ```

3. Open <http://localhost:8000> in your browser.
4. Press Ctrl+C in Terminal to stop the server.

If you see "Address already in use", use another number, such as 8001, in both
the command and the web address.

You need an internet connection, because the Excel reader (SheetJS) loads from
its own website.

## Update the company list

1. Edit the Excel file, or replace it with a new one.
2. Save it in this folder as **`AM Company List.xlsx`**.
3. Reload the page. If the site is online, upload the new file to your host too.

`AM_Company_List.xlsx` (with underscores) also works, but only when there is no
file named with spaces. Keep just one of them here to avoid showing an old list.

### What the file must contain

Two sheets, with these exact names:

| Sheet | Badge on the card |
| --- | --- |
| `AMUK_List` | AMUK |
| `New_List` | NEW |

The first row of each sheet must hold the column headings. Columns can be in any
order, and extra columns are ignored.

| Column | What to enter |
| --- | --- |
| Company | Company name. Rows without one are skipped. |
| Organisation type | Any text |
| BJT, DED, MEX, MJT, PBF, SHL, VPP | `Yes` if the company uses the process; otherwise leave empty |
| Technology detail | Any text |
| Sells machines / makes parts | Text starting with `Sells`, `Makes`, `Both` or `Neither`. You can add detail after it, such as `Sells (metal powders)`. |
| Website | Full address, such as `https://example.com`. `Not confirmed` or an empty cell hides the button. |

Companies are listed A to Z, whatever their order in the file. A company in both
sheets appears twice.

If a sheet or column is missing, the page says which one.

**The Excel file is public once the site is online.** Anyone can download it, so
do not keep private notes in it, including in extra columns or sheets.

## Files

| File | Purpose |
| --- | --- |
| `index.html` | Page structure and wording |
| `styles.css` | Colours, fonts and layout. The main colours are at the top. |
| `app.js` | Reads the Excel file, filters and page numbers. Settings are at the top. |
| `AM Company List.xlsx` | The company data |
