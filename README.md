# Bhraman GUI

This project has two front-ends that share the same data and logic:

- a desktop Tkinter app (`bhraman_gui.py`), and
- a **web app** (`webapp.py`) with a responsive, styled interface.

Both create trip records in the Excel workbook and generate a completed Word
document for one record at a time.

## Run (web app)

1. Install the packages: `py -m pip install -r requirements.txt`
2. Start the server: `py webapp.py`
3. Open http://127.0.0.1:5000 in your browser.

The web app supports searching, adding, editing, a Bikram Sambat calendar
picker on every date field, user-profile auto-fill, office suggestions for the
destination, and one-click Word download.

## Run (desktop)

1. Install the packages: `py -m pip install -r requirements.txt`
2. Double-click `Run Bhraman GUI.bat`.
3. Choose **New record...** to enter a trip, expenses, and report details. The
   app calculates expense totals and adds the record to the workbook.
4. Select a record (use Search if needed), then choose **Create Word document...**.
5. Choose where to save the completed document.
6. To change a record, select it and choose **Edit record...**. The form opens
   pre-filled from the workbook; saving updates that same row instead of adding
   a new one. Page 3 (the bill) auto-fills its arrival/return location, dates,
   and travel method from the Page 1 trip details.

## Input helpers

- **Nepali (Bikram Sambat) calendar picker**: every date field (order date, trip
  start/end, arrival, stay, return, letter dispatch, report date) has a 📅
  button that opens a month calendar grid (BS 2000–2100, accurate month lengths
  in `bs_calendar.py`). Navigate months with ‹ › or the year/month lists, click
  a day, and it writes the date as `YYYY/MM/DD`.
- **Unicode search & typing**: Devanagari input and the record search work
  normally (a Devanagari-capable font such as "Nirmala UI" is selected
  automatically). The name/code/office/destination/travel fields are editable
  drop-downs that filter as you type.
- **Page 3 table**: the bill page is laid out like the Word document's
  दैनिक तथा भ्रमण खर्चको बिल table (outbound / stay / return rows plus a
  totals row) with automatic जम्मा and कुल जम्मा calculation.

The app starts with the workbook and Word form in this folder. Use **Browse...**
to select different files. New rows retain spreadsheet formatting and the
workbook's existing rows and formulas. The Word form keeps its existing layout;
review generated documents before printing or submitting them.

## Data (offices, users, and search)

A local SQLite database `bhraman.db` (created automatically on first run) stores:

- **Offices** (`office_seed.py` seeds 142+ Survey Offices). The **Destination**
  field is a searchable drop-down of these office names.
- **User profiles**: pick a profile from the **User profile** bar to auto-fill
  the constant fields (name, employee code `संकेत नं`, designation `पद`,
  office `कार्यालय`, address `ठेगाना`). Use **Save profile** to store the current
  values and **Delete profile** to remove one. Use **Import profiles...** to
  build/update profiles automatically from the names and constant fields already
  in the loaded workbook.
- **Already-used values**: the name, code, office, destination, travel method,
  and location fields are editable drop-downs pre-filled with values already
  present in the workbook, so you can pick a past value or type a new one.
