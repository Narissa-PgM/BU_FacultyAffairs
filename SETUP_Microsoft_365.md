# Faculty files with Microsoft 365 (Outlook, Forms, SharePoint)

The checklist works with Microsoft as well as Google. This is the setup that keeps files inside BU’s own Microsoft 365, with no premium license.

## What faculty see
Each checklist item marked **File needed** shows **Upload with your BU login**. It opens the department’s Microsoft form. They sign in with their BU login, pick the item, attach the file and submit. The file lands in the department’s SharePoint folder, and Faculty Affairs gets an Outlook email.

## 1. Make the form (about 10 minutes)
1. In the department’s Microsoft 365 group or Teams team, open **Forms** and create a **group form**. A group form saves uploads to the group’s SharePoint document library. A personal form saves them to your own OneDrive instead.
2. Settings: **Only people in my organization can respond**. Microsoft only allows file uploads with this setting, so faculty sign in with their BU login.
3. Questions:
   - **Faculty ID** (text, required)
   - **Which item is this?** (choice): BU CV, Personal statement, Evaluator list, Teaching and mentoring hours, Grants and funding list, Signed offer letter, Appointment paperwork, Training certificates, Other
   - **Upload the file** (Upload file question: allow several files, PDF, Word or image, up to 10 MB each)
   - **Anything we should know?** (text, optional)
4. Select **Collect responses**, copy the link.

## 2. Connect the checklist
Paste the form link into `faculty-form.html` on the line `const DEFAULT_MS='';` (between the quotes), or add it to the checklist link as `&ms=` followed by the link. The Upload buttons then open the form.

## 3. File each upload and email Faculty Affairs (Power Automate, standard connectors)
1. **Microsoft Forms: When a new response is submitted** (choose the group form).
2. **Microsoft Forms: Get response details.**
3. **SharePoint: Create new folder** in the department library: `Faculty dossier files/<Faculty ID>`.
4. **Apply to each** file in the upload answer, then **SharePoint: Copy file** into that folder, named with the date and the item.
5. **Office 365 Outlook: Send an email (V2)** to Faculty Affairs with the faculty ID, item and a link to the folder.
6. Optional: **Excel Online: Add a row** to a log table in SharePoint.

All of these are standard connectors. Avoid the **When an HTTP request is received** trigger: it is premium, and the flow cannot run without that license.

## Without any setup
**Save** on each item downloads a ready email to Faculty Affairs with the file attached. It opens in Outlook as a draft to send.

## Before using real faculty records
Confirm with BU IT and the Data Trustee that the SharePoint site is approved for confidential personnel records, and limit the folder to Faculty Affairs staff.
