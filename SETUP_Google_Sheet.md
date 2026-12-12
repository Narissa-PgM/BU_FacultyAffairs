# Connect the faculty checklists to a Google Sheet

About 5 minutes. After this, every checklist a faculty member submits becomes a new row in the sheet, and you get an email each time. Nothing is overwritten.

## 1. Make the sheet and paste the script
1. Sign in to your Gmail account and create a new Google Sheet. Name it **Faculty checklist submissions**.
2. In the sheet, choose **Extensions → Apps Script**.
3. Delete what is in the editor and paste everything from **Code.gs**.
4. On the line `const LIST_KEY = 'change-me-to-a-private-word';`, replace the words between the quotes with a private word of your own. Keep it; the tracker needs it.
5. Select **Save**.

## 2. Deploy it as a web app
1. Select **Deploy → New deployment**.
2. Next to **Select type**, choose the gear icon, then **Web app**.
3. Set **Execute as: Me** and **Who has access: Anyone**.
4. Select **Deploy**, then **Authorize access** and allow it for your account. (Google shows a warning for scripts you wrote yourself; choose **Advanced → Go to the project**.)
5. Copy the **Web app URL**. It ends in `/exec`.

## 3. Connect the tracker
1. Open the site, choose **Manager view → 7 Status trackers → Excel in and out → Settings**.
2. Paste the Web app URL, type your private word, and select **Connect**.
3. From now on, the Faculty view form sends straight to the sheet, and **Checklist submissions → Pull new submissions** brings the rows into the tracker.

To make the form work on its own page too, paste the URL into `faculty-form.html` on the line `const DEFAULT_API='';` (between the quotes).

## What you get
- **All submissions** tab: one row per submission, with reference number, time, form, faculty ID, name, section, items done, every answer, and the full data.
- One tab per checklist type, with one column per checklist item.
- An email for each submission.
- **File → Download → Microsoft Excel** whenever you want the Excel file.

## Attached files
Each checklist item has **Attach a file** and **Save**. With the script connected:
- The file is saved in Drive under **Faculty dossier files / Faculty ID and name / checklist name**, named with the date and the item.
- To use the department's shared folder instead, open that folder, copy the part of its address after `/folders/`, and paste it into `const FILES_FOLDER_ID = '';` in the script. Then redeploy (see below).
- The **Files** tab logs every file with a link, and you get an email with the links.
- PDF, Word, JPG and PNG only, up to 10 MB each.

Without the script connected, **Save** makes a ready email to Faculty Affairs with the file attached. The faculty member opens it and selects Send.

## If you change the script later
Choose **Deploy → Manage deployments → Edit → Version: New version → Deploy**. The URL stays the same.

## Note
This is for the work sample with synthetic data. For real faculty records at BU, the same setup would be built with Microsoft Forms, Excel in SharePoint and Power Automate, so the data stays in BU's own systems.
