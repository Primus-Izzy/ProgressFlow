# Publishing ProgressFlow on the Google Workspace Marketplace

This guide takes ProgressFlow from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for ProgressFlow and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/ProgressFlow/ |
| Privacy policy | https://primus-izzy.github.io/ProgressFlow/privacy.html |
| Terms of service | https://primus-izzy.github.io/ProgressFlow/terms.html |
| Support | https://github.com/Primus-Izzy/ProgressFlow/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "ProgressFlow" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > ProgressFlow**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `progressflow`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `ProgressFlow` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/drive.file` | See, edit, create, and delete only the specific Google Drive files the add-on uses | Creates the ProgressFlow Exports folder and the CSV files you export in it. It only reaches files ProgressFlow created, not the rest of your Drive. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the ProgressFlow menu, the sidebar, the Settings dialog and result messages inside Google Sheets. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Creates and updates the Students, Assignments, Grades, Attendance, Progress Reports and At-Risk Students sheets in the spreadsheet where the add-on is used, and reads them for the sidebar. It cannot access any other file. |
| `https://www.googleapis.com/auth/userinfo.email` | See your primary Google Account email address | Reads your own email address to fill the Recorded By column of an attendance record. It is not sent anywhere and is not used for anything else. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing ProgressFlow, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "ProgressFlow 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/ProgressFlow/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | ProgressFlow |
| Short description (200 characters max) | Record marks and attendance, see weighted overall grades under your own categories and grade scale, flag at-risk students and generate progress reports. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Teacher & admin tools |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/ProgressFlow/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/ProgressFlow/privacy.html |
| Support URL | https://github.com/Primus-Izzy/ProgressFlow/issues |

Detailed description to paste:

```text
ProgressFlow turns a Google Sheets spreadsheet into a student progress tracker for teachers. One click creates sheets for students, assignments, marks and attendance.

Record a mark from the sidebar and ProgressFlow calculates the percentage and the grade label. Marks are worked out the way your school grades: you set the weighted categories (for example Homework 20%, Quizzes 30%, Exams 50%) and your own grade scale, with any labels, and every overall grade, report and at-risk list uses them. Correcting a mark or an attendance record replaces the earlier one instead of counting it twice, and categories with no marks yet are left out of the weighting and said so.

The Overview shows the class average, attendance rate, how many students are at risk and how many students have each grade. One click lists the students below your at-risk threshold, and progress reports for one student or the whole class are written to a sheet.

Exporting is a guarded step: you choose the columns, student contact details, special needs and notes are left out unless you tick them, and the CSV is saved as a private file in a folder ProgressFlow creates in your Drive. ProgressFlow only works with the spreadsheet you open it in and calls no external service.

Features:
- One-click setup of Students, Assignments, Grades and Attendance sheets; setup never overwrites existing data
- Weighted grade categories you define, with categories that have no marks yet left out of the average
- Your own grade scale: any labels, optional grade points, checked to cover 0-100% with no overlaps
- Record or correct a mark: one mark per student and assignment, never counted twice
- Attendance with Present, Absent, Tardy and Excused; one record per student and day
- Overview with class average, attendance rate, at-risk count and grade distribution
- At-risk list of students below your threshold, on its own sheet
- Progress reports for one student or the whole class, with the weighted breakdown and attendance
- Recalculate Letter Grades after you change the scale
- Guarded CSV export: choose the columns, private ones off by default, confirmation, private file in a ProgressFlow Exports folder

How to use:
1. Open a spreadsheet and choose Extensions > ProgressFlow > Initialize Student Tracker.
2. Choose Extensions > ProgressFlow > Settings to set your grade categories and weights, your grade scale, the at-risk threshold, class name and school year.
3. Open the sidebar and add students on the Students tab and assignments on the Assignments tab, choosing a grade category for each.
4. Record marks on the Grades tab and attendance on the Attendance tab; recording again for the same assignment or day corrects it.
5. Use the Overview for class figures and Flag At-Risk for the at-risk sheet; open a student and choose View Progress for their weighted grade.
6. On the Reports tab, generate progress reports, review the weighted summary, or export chosen columns as a private CSV.

ProgressFlow is free and open source: https://github.com/Primus-Izzy/ProgressFlow
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
