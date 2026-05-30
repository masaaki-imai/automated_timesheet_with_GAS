![Demo: editing the Year/Month cell regenerates the timesheet](./images/demo.gif)

# gas-timesheet-generator

Auto-generate a monthly timesheet in Google Sheets with [Google Apps Script](https://developers.google.com/apps-script).

Change the **Year/Month** cell, and the script rebuilds the whole table: dates, weekdays, weekends, and Japanese public holidays are filled in automatically, with sensible default working hours on weekdays.

## Features

- **Edit one cell, regenerate the month.** Change the Year/Month cell and the table below is rebuilt instantly.
- **Dates & weekdays** filled automatically for the correct number of days (handles 28–31 day months and leap years).
- **Weekends & Japanese public holidays** are marked as days off (`OFF`) with no times. Holiday names are written into the Notes column.
- **Default work hours** on weekdays (Start `9:00` / End `18:00` / Break `1:00`) — all configurable.
- **Daily / cumulative working-hour formulas** are set automatically.
- **Auto-renames the tab** to `YYYYMM` (e.g. `202608`).

## Setup

1. Open your Google Sheet → **Extensions → Apps Script**.
2. Paste the contents of `[timesheet_generator_en.gs](./timesheet_generator_en.gs)` (English) or `[timesheet_generator_jp.gs](./timesheet_generator_jp.gs)` (Japanese) and **save**.
3. Add an **installable trigger** (required, because the script reads the holiday calendar):
  - In the Apps Script editor, click the **clock icon (Triggers)** → **Add Trigger**
  - Choose which function to run: `**onEditYearMonth`**
  - Choose which deployment should run: **Head**
  - Select event source: **From spreadsheet**
  - Select event type: **On edit**
  - **Save**, then authorize the requested permissions (Spreadsheet & Calendar).
   The trigger dialog should look like this:
   ![Apps Script "Add Trigger" dialog with the settings above](./images/gas_setting_screen.png)
4. Edit the **Year/Month** cell. The table regenerates automatically.

## Holidays

Japanese public holidays are read from the built-in Google holiday calendar. The calendar ID differs by account language, so both are tried:

- `en.japanese#holiday@group.v.calendar.google.com`
- `ja.japanese#holiday@group.v.calendar.google.com`

Make sure the **"Holidays in Japan"** calendar is subscribed in your Google Calendar. If it cannot be read, the script still runs — only weekends are marked.

## License

MIT — anyone is free to use, copy, modify, and redistribute this. See [LICENSE](./LICENSE).