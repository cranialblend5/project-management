# Project Management Control Tower

A browser application for running a project from one Excel workbook: the same reports as the project monitor page, plus editing, saving and version control.

**Open the application:** https://cranialblend5.github.io/project-management/

## What it does

- **Reports.** Shows the project monitor page (overview, weekly 4-box, timeline, homework, actions, Explore, RAID, deliverables, status report) fed with the workbook you open. The monitor page is read from the `Dashboard` folder next to the workbook, so the reports are the same pages with the same rules.
- **Edit workbook.** Every sheet of the workbook can be edited in the browser. Lists, dates and numbers follow the workbook. Calculated cells are refreshed at once by a built-in formula engine.
- **Save.** Writes the same `.xlsx` file back to the folder. Formats, formulas, filters and all other sheets are kept. Only the cells you changed are written.
- **Versions.** Every save is a version that can be restored: the SharePoint version history in live mode, the `History` folder in folder mode. A change log (`PM_App_Change_Log.csv`) records who changed which cell.
- **Live clock and refresh.** The header shows the current time (local, US Central, India), when the workbook was last saved and when it was last read. With Auto on, the page reloads when someone else saves the workbook.

## Where the data lives

The application is only code. **No project data is stored in this repository or sent anywhere.** The workbook, the monitor page and the versions stay in SharePoint (or in the synced folder). The browser reads and writes them there directly.

## Two ways to open the workbook

### 1. Live from SharePoint (one editor at a time, everyone else views)

The page signs the person in with Microsoft and talks to SharePoint through Microsoft Graph, straight from the browser.

- Everyone who can open the SharePoint folder can view the reports and the workbook. The page checks SharePoint every 15 seconds and redraws when a new version is saved.
- **Start editing** takes a SharePoint check out. While one person holds it, nobody else can change the workbook, here or in Excel. **Save** uploads the workbook and checks it in as a new version with a note. **Finish editing** gives the lock back. The lock is also given back after 10 minutes without changes and when the page is closed.
- **Versions** lists the SharePoint version history of the workbook. Any version can be restored. A change log (`PM_App_Change_Log.csv`) in the `History` folder records who changed which cell.
- Permissions are the SharePoint permissions. Read access views. Edit access edits. Access is given and removed in SharePoint, not here.

**One time set up by the directory administrator**

1. Microsoft Entra admin center, App registrations, New registration. Single tenant.
2. Platform: Single page application. Redirect URI: `https://cranialblend5.github.io/project-management/auth.html`
3. API permissions, Microsoft Graph, delegated: `Files.ReadWrite.All` and `User.Read`. Grant consent for the organisation.
4. Give the project lead the Application (client) ID and the Directory (tenant) ID.

The application has no secret and no permission of its own. It can only do what the signed in person is already allowed to do in SharePoint.

**One time set up by the project lead**

Open the application, press **Set up**, enter the two IDs and the address of the SharePoint folder that holds the workbook, then **Copy team link**. Put that link next to the workbook in SharePoint (New, Link). The IDs and the folder address travel in the link and are kept in each person's browser. They are not stored in this repository.

A file placed inside SharePoint cannot do this job by itself. SharePoint opens HTML files in a sealed frame with no network access, so the page has to be served from outside and sign in.

### 2. From a synced folder

1. In Teams or SharePoint, sync the `Control Tower Dash Website` folder to your computer with OneDrive.
2. Open the application link in Chrome or Edge.
3. Press **Open folder**, choose that folder and allow editing.
4. If the folder has more than one workbook, choose the one to work on.
5. Use **Reports** to read, **Edit workbook** to change, **Save** to write, **Versions** to restore.

In this mode every save first copies the workbook as it was into the `History` folder, and an `ORIGINAL` copy is kept the first time. Close the workbook in Excel before saving. If two people save at about the same time, the second save is applied on top of the first and only the edited cells are written.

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
- `pm/sp.js`: Microsoft sign in and the Microsoft Graph calls for the live SharePoint mode. `auth.html` is the page the sign in window returns to. `pm/msal-browser.min.js` is Microsoft's sign in library (MIT licence), kept here so nothing loads from a third party.
- `pm/xlsx.js`: reads and patches the `.xlsx` file in place.
- `pm/calc.js`: formula engine for the functions used in the workbook. On opening, every formula result is compared with the value Excel stored. A cell the engine does not reproduce is left for Excel and listed under Help.
- `test/`: automated tests in headless Chrome with a synthetic workbook. `run1.py` and `run2.py` cover the workbook engine and folder mode, checked against LibreOffice. `run3.py` runs two editors and one reader against `sim.py`, a stand in for SharePoint that follows the lock behaviour measured on a real library. `run4.py` checks the sign in wiring.
