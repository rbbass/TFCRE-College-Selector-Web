# TFCRE College Selector

A single-page tool for exploring how a university's academic departments could be regrouped into six new colleges. The department data is built into the page, so you can start right away: rate how closely departments relate to one another, then build, score and compare college plans.

Everything runs in the browser. There is no server and no build step, and nothing leaves your machine unless you save a file.

## Running it

The hosted version is at **https://rbbass.github.io/TFCRE-College-Selector-Web/**. It is published with GitHub Pages from the `main` branch, root folder, so pushing to `main` updates the site.

You can also open `index.html` directly in a browser.

This repository started as a copy of [TFCRE-College-Selector](https://github.com/rbbass/TFCRE-College-Selector). To bring in later changes from it: `git fetch upstream && git merge upstream/main`.

## Department data

The department data comes from `Input Files/Departments and Attributes - AY26 Data.xlsx` (first sheet, columns A to M) and is built into the page; users cannot upload their own. Column J ("Awards Received, FY26", formerly "Research Expenditures FY26") is not used and is skipped. Columns N to P (NET and the two "Exp. per $1 Revenue" ratios) and the free-text notes in column Q are left out, so they are not in the published page.

To update the data, save the new spreadsheet over `Input Files/Departments and Attributes - AY26 Data.xlsx` (or change `SRC` in the script), put the plan CSVs to build in into `College Plans` and list them in `BUILT_IN` at the top of the script (display name and file name), and run:

```
python tools/update_data.py
```

It rewrites the `DATA` and `PLANS` arrays near the top of the script in `index.html`. Each built-in plan gets the display name `BUILT_IN` gives it (`plan - Model 1 - 12-4-26.csv` becomes "Model 1"), whatever its Plan column says. Pass a different path to read another file. It needs `openpyxl` (`pip install openpyxl`).

The spreadsheet layout the page expects:

| Column | Contents |
|---|---|
| A | Department (unit) name. Rows without a name are ignored. |
| B | Current college (optional). Detected when the header contains "college", "school" or "division", or when most values are text. |
| Remaining columns | Numbers: faculty counts, student credit hours (SCH), headcounts, research and financial figures, and so on. `$`, `,` and `%` are handled; blanks count as missing. |

Two total columns are added: **Total # FT Faculty, F26** (headers containing "Faculty TT" and "NTTF") and **Student Headcount Total** (headers containing "UG Students" and "Grad students"). The Plans comparison dropdown and the "Suggest from affinity" balance dropdown leave out # GAs Inst. of Rec., F26 and # Faculty PT, F26.

Text in parentheses in a header is dropped from the display name. Some headers are then renamed for display by the `RENAME` map in `index.html` (the three faculty counts and Total SCH get ", F26", and # GAs becomes "# GAs Inst. of Rec., F26", shown as "GAs Inst. of Rec., F26" in the College summary). The two totals are placed right after "# Faculty PT" and "number of Grad students headcount".

## What it does

### Design colleges tab
- Drag departments from the unassigned pool into six colleges (or tap a department, then tap a college). Rename a college by editing its title.
- Departments are color-coded by their current college.
- A summary table shows the sum of each column for each new college, plus the affinity kept inside each college. "Download College Summary Data" saves it as a formatted Excel workbook with four sheets: the summary; Charts, with horizontal bar charts of the six colleges' Total SCH, Total # FT Faculty, student headcount (undergraduate and graduate stacked), Awards Received and Proposal $ Requested; each college's departments with a subtotal; and notes on where each measure comes from. The charts are drawn in the browser and placed in the sheet as pictures, because ExcelJS cannot write native Excel charts. The workbook is built in the browser with ExcelJS, which is loaded from cdnjs the first time the button is used, so that one step needs an internet connection.
- **Suggest from affinity** groups the departments automatically to keep high-affinity departments together. Options: how even the college sizes must be, an optional financial balance (keep each college's total for a chosen column within a tolerance of the average), and whether to keep departments you have already placed. **Undo suggestion** restores the previous arrangement.
- **Load a stored plan** opens a plan CSV as the working arrangement.
- **Plans**: Model 1, Model 2, Model 3, Model 4 and House Proposal are built in, marked "built-in", and cannot be deleted. They are listed in that order right below the current working plan, and the four Models are in bold (the `FEATURED` set in `index.html`). Save the current arrangement, tick two or more plans to compare them, and save each plan as its own CSV. Below the plan list are four comparisons, each with its own column dropdown, balance table and side-by-side bars. They start on Total SCH, Total # FT Faculty, Awards Received and Proposal Prorated Total $ Requested (`CMP_DEF` in `index.html`), and each can be switched to any other column. Bars are colored by college number: colleges 1, 2 and 3 use the colors of the current Engineering, Business and Humanities units, and 4, 5 and 6 are blue, amber and magenta (`bHue` in `index.html`). "Save CSV" beside a plan saves it as stored. After you load a plan and rename its colleges or move departments, its button becomes **Save CSV with your changes**, which saves your edited version under that plan's name; the working plan's own "Save CSV" also uses the name of the plan it was loaded from.

### Comparison with Current Colleges tab
- Compares plans with the university's current colleges, taken from column B of the department data. The three CLAS groups (Humanities, Social Sciences, Natural Sciences) count as one college, CLAS, which gives eight current colleges.
- Tick any of the plans (the current working plan, the built-in plans and plans saved in this browser). Each ticked plan is shown next to the current colleges.
- The same four comparisons as the Plans box: a column dropdown, balance table and bars for each, starting on the same columns, plus the unit placement table. Plan bars use the Plans box colors; the current colleges' bars use the colors of their units' dots, with CLAS in the Humanities color.

### Department affinity tab
- Pick a department, then drag every other department into one of four nested squares: little, some, moderate or high affinity (weights 0, 1, 4 and 8, used internally).
- Pairs you have not rated count as moderate affinity when the departments share a current college, and little otherwise. "Apply both ways" makes a rating symmetric.
- Save and load the ratings as a CSV.
- **Load TFCRE Affinities** replaces the current ratings with the ones in `Input Files/TFCRE-affinities.csv`, which is built into the page (Undo load restores the previous ratings). After editing that file, run `python tools/update_data.py` to rebuild it into the page.
- **Load Flat Start Affinities** clears all ratings, so departments that share a current college are at moderate affinity and all others at little.
- **Reset All Affinities** rates every pair of departments as little affinity, including those that share a current college.
- Undo load restores the ratings from before any of these three buttons, or a CSV load.
- An **Affinity map** below the squares shows every department as a dot, colored by its current college. Departments with high affinity (directly or through shared neighbors) sit close together, and those with little affinity sit far apart. Hover over a dot to see its name; click it to rate that department.

## File formats

**Affinities** (`department-affinities.csv`): one row per rated pair.

```
Department,Related department,Weight
Biology,Chemistry,8
```

Weight is 0, 1, 4 or 8. The file includes the same-college defaults and any pairs you deliberately lowered to 0, so loading it recreates your ratings exactly. Loading replaces current ratings; **Undo load** restores them.

**Plans** (one file per plan, `plan - <name>.csv`): one row per placed department, plus a row for each empty college so its name is kept.

```
Plan,Department,College number,College name
Plan A,Biology,1,Natural Sciences
Plan A,,2,College 2
```

College number is 1 to 6. Department names are matched to the department list ignoring capitalization. Files that hold several plans also load: "Add plan files" imports them all, and "Load a stored plan" uses the first.

## Where data is kept

Working state is saved in the browser's local storage, so it is private to one browser on one device: college assignments, plans you save, affinity ratings and the defaults setting. Clearing site data erases it. Use the CSV save buttons for backups and to share work with colleagues, who load your CSVs.

## Data privacy

Departmental financial and enrollment data can be sensitive. The built-in data is part of `index.html`, so anyone who can open the hosted page can see it. The `.gitignore` still excludes spreadsheets and a `data/` folder so other data files are not committed by accident.

## Development

The whole app is `index.html`: markup, styles and script in one file, with no external dependencies. Edit it and reload.

Notes for working on it:

- Suggestions use a local search (random restarts plus perturbation) that maximizes within-college affinity under size limits, with a soft penalty for college totals outside the balance tolerance.
- When the page is not hosted inside Claude, CSV saves use a normal browser download. Inside Claude's artifact viewer they go through the viewer's save prompt.
