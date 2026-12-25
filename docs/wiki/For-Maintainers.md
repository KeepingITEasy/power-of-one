# For Maintainers

## What is in the repository

| File | Purpose |
|---|---|
| `index.html` | The whole web page: layout, analysis and charts |
| `help.html` | These help pages, built from `docs/wiki/` |
| `docs/wiki/` | The help articles, in Markdown |
| `assets/` | Logos and icons |
| `Scripts/extract.py` | Reads the monthly files |
| `Scripts/build_reports.py` | Builds the formatted Excel reports |
| `Scripts/build_help.py` | Turns the articles into `help.html` |
| `Scripts/dashboard_template.html` | Layout for a simpler offline dashboard |

`Source Data/`, `Reports/` and all spreadsheets are ignored by git. **Never commit member data.**

## Build the offline reports

Tested with Python 3.13.

1. In the project folder, create `Source Data` and `Reports`.
2. Put the monthly files in `Source Data`, each name starting with `YYYY-MM`.
3. Optional: add a roster as `Source Data/Rosters/<Chapter name>.csv`, one name per line.
4. From the project folder, run:

```bash
python3 -m pip install openpyxl pandas
```

```bash
python3 Scripts/build_reports.py
```

`Reports` then holds the main workbook, one workbook per chapter in `Reports/Chapters`, and an offline dashboard.

**Choose your regions first.** `REGIONS` near the top of `Scripts/extract.py` limits the reports to IL Central, the three IL Northern regions and IA 2. Change the list for your area, or use `None` for every region.

If a synced folder such as OneDrive times out while saving, set `POWER_OUT` to an existing folder elsewhere and copy the results in.

## Publish a change

1. Test `index.html` through a local web server with real files: file picker, drag and drop, light and dark mode, and phone width.
2. If the calculations changed, make the same change in `index.html` and `Scripts/`, and check that the numbers match.
3. Update the version and date in `APP`, near the top of the script in `index.html`.
4. Push to `main`. GitHub Pages publishes it, usually within a few minutes.
5. Update the articles in `docs/wiki/`, including [[Version History]], then run `python3 Scripts/build_help.py` and push `help.html` too. Copy the same articles to the repository's GitHub wiki.

## Credits and trademarks

Not an official BNI Global product. BNI® is a registered trademark of BNI Global, LLC. Chapters adapting this tool should check they may use the BNI logo.
