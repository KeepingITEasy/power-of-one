# Troubleshooting and Known Limits

## Common fixes

| Problem | Try this |
|---|---|
| Only one file loads, or a new feature is missing | Reload fully: **Cmd+Shift+R** on a Mac, **Ctrl+F5** on Windows |
| "can't tell the month" | Put the month in the file name, like `2026-10` |
| "no 'Power of One' sheet" or "unexpected columns" | Use the original spreadsheet, not a copy with renamed sheets or columns |
| Someone who left still appears | Save a roster. See [[Chapter Rosters]] |
| A member appears twice | Their name is spelled differently in two months |
| My roster is gone | It is saved per browser. Paste it again on this computer |
| The page is slow | A nationwide file has 70,000+ members. Pick a region or chapter |

## Known limits in version 1.0

Please double-check these before acting on them:

- **People with the same name.** Members are matched by name. With a nationwide file, someone who left can be mistaken for a different person elsewhere with the same name, and shown as a chapter move. Confirm any surprising move.
- **Skipped months.** If a month is missing, the trend treats the months on either side as if they were next to each other, which makes changes look faster.
- **Averages include different people over time.** "Since" figures on group averages compare whoever was present in each month. Members joining or leaving can move the average without anyone's results changing.
- **Focus area ties.** When several categories are at the same level, CEUs is listed first, though another may be easier to improve.

## Report a problem

Open an [issue](https://github.com/KeepingITEasy/power-of-one/issues). Describe what you did and what you saw, and **leave out member names and spreadsheets**.
