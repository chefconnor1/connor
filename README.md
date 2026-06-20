# Goal Setting Apps Script

This repository contains a Google Apps Script project for a goal-setting Google
Sheet. The script adds a **Goal Setting** menu and can build a workbook with:

- Dashboard
- Goals
- Milestones
- Weekly Check-ins
- Daily Actions

## Setup

Install dependencies:

```sh
npm install
```

Log in to clasp:

```sh
npm run login
```

If the browser redirects to `localhost:8888` and shows a connection error, copy
the full URL from the browser address bar and paste it back into the terminal
prompt. That URL contains the one-time authorization code clasp needs.

## Connect to a spreadsheet Apps Script project

### Option A: link to an existing Apps Script project

Copy the example clasp config and replace the placeholder with the Apps Script
script ID for the Google Sheet:

```sh
cp .clasp.example.json .clasp.json
```

Then edit `.clasp.json`:

```json
{
  "scriptId": "PASTE_YOUR_APPS_SCRIPT_ID_HERE",
  "rootDir": "."
}
```

For a bound Google Sheet script, open the Sheet, go to **Extensions > Apps
Script**, then copy the script ID from **Project Settings > Script ID**.

### Option B: create a bound Apps Script project for an existing Sheet

If the Sheet does not have an Apps Script project yet, copy the spreadsheet ID
from the Google Sheet URL and run:

```sh
npx clasp create --type sheets --title "Goal Setting" --parentId SPREADSHEET_ID --rootDir .
```

The spreadsheet ID is the long value between `/d/` and `/edit` in the Sheet URL.
This command creates the local `.clasp.json` file automatically.

## Push the code

Push the code:

```sh
npm run push
```

After pushing, reload the Google Sheet. The **Goal Setting** menu should appear.
Use **Goal Setting > Build / refresh workbook** to fill out the workbook tabs.

To fill a Sheet directly from clasp, run:

```sh
npx clasp run setupGoalSettingWorkbookById --params '["SPREADSHEET_ID"]'
```
