# Project Management Control Tower

A browser application for running a project from one Excel workbook: the same reports as the project monitor page, plus editing, saving and version control.

**Open the application:** https://cranialblend5.github.io/project-management/

## What it does

- **Reports.** Shows the project monitor page (overview, weekly 4-box, timeline, homework, actions, Explore, RAID, deliverables, status report) fed with the workbook you open. The monitor page is read from the `Dashboard` folder next to the workbook, so the reports are the same pages with the same rules.
- **Edit workbook.** Every sheet of the workbook can be edited in the browser. Lists, dates and numbers follow the workbook. Calculated cells are refreshed at once by a built-in formula engine.
- **Save.** Writes the same `.xlsx` file back to the folder. Formats, formulas, filters and all other sheets are kept. Only the cells you changed are written.
- **Versions.** Every save first copies the workbook as it was into the `History` folder. The first time a workbook is opened an `ORIGINAL` copy is kept. Any version can be restored. A change log (`PM_App_Change_Log.csv`) records who changed which cell.
- **Live clock and refresh.** The header shows the current time (local, US Central, India), when the workbook was last saved and when it was last read. With Auto on, the page reloads when someone else saves the workbook.

## Where the data lives

The application is only code. **No project data is stored in this repository or sent anywhere.** The workbook, the monitor page and the versions stay in the project folder on your computer (the OneDrive synced copy of the Team site folder). The browser reads and writes them there.

## How to use it

1. In Teams or SharePoint, sync the `Control Tower Dash Website` folder to your computer with OneDrive.
2. Open the application link in Chrome or Edge.
3. Press **Open folder**, choose that folder and allow editing.
4. If the folder has more than one workbook, choose the one to work on.
5. Use **Reports** to read, **Edit workbook** to change, **Save** to write, **Versions** to restore.

Close the workbook in Excel before saving from the application. If two people save at about the same time, the second save is applied on top of the first and only the edited cells are written.

Safari and Firefox cannot open a folder. There you can open a single workbook file, edit it and download the result.

## Folder layout expected

```
Control Tower Dash Website/
  <workbook>.xlsx                 the integrated project plan
  Dashboard/<monitor page>.html   the project monitor page that draws the reports
  History/                        versions and the change log (created if missing)
```

## Files

- `index.html`, `pm/app.css`, `pm/app.js`: the application.
- `pm/xlsx.js`: reads and patches the `.xlsx` file in place.
- `pm/calc.js`: formula engine for the functions used in the workbook. On opening, every formula result is compared with the value Excel stored. A cell the engine does not reproduce is left for Excel and listed under Help.
- `test/`: automated tests (headless Chrome with a synthetic workbook, checked against LibreOffice).
