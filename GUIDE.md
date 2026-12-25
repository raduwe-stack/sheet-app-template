# Installation Guide (Version 1.1.2)

This guide is for everyone. No coding needed. Use a **computer** with Chrome for the installation. Afterwards the app works on any phone.

**You need:** one Google account (Gmail). All data will be stored in the Google Drive of this account.

---

## Step 1: Download the code

1. On the GitHub page of this project, click the green **Code** button, then **Download ZIP**.
2. Open (extract) the ZIP file. Everything you need is in the folder **`apps-script`**.

You do not need a GitHub account.

## Step 2: Create an Apps Script project

1. Open **https://script.google.com** and sign in with your Google account.
2. Click **New project**.
3. Click **Untitled project** at the top, type a name such as `Library`, and click **Rename**.

## Step 3: Paste the files

Open each file from the `apps-script` folder with a text editor such as Notepad, select everything, copy, and paste.

**a. The first file.** The new project already has a file called **Code.gs**. Click the three dots beside it, choose **Rename**, and type `Config`. Delete everything in it and paste the content of `Config.js`.

**b. Six more script files.** For each one, click **+** beside **Files**, choose **Script**, type the name exactly as below, delete what is in it, and paste.

| Name in Apps Script | Paste from |
|---|---|
| `Access` | `Access.js` |
| `Core` | `Core.js` |
| `LoanFlow` | `LoanFlow.js` |
| `Package_Library` | `Package_Library.js` |
| `Reports` | `Reports.js` |
| `Text` | `Text.js` |

**c. The page.** Click **+**, choose **HTML**, and type `Index` (capital I, without `.html`). Delete what is in it and paste the content of `Index.html`.

**d. The project settings.** Click the gear icon (**Project Settings**) on the left and tick **Show "appsscript.json" manifest file in editor**. Go back to the **Editor**, open **appsscript.json**, delete everything, and paste the content of `appsscript.json`.

Press **Ctrl+S** to save.

## Step 4: Run `setup()` and give permission

1. Open the file **Config**.
2. In the bar at the top, choose **setup** in the function list, then click **Run**.
3. Google asks for permission. Click **Review permissions** and choose your account.
4. You will see **"Google hasn't verified this app"**. This is normal, because the script is your own copy and not a published product. Click **Advanced**, then **Go to Library (unsafe)**, then **Allow**. If Google shows a list of boxes, tick them all.
5. Wait until the **Execution log** shows **SETUP COMPLETE**.

A new spreadsheet called **Library** is now in your Google Drive.

## Step 5: Deploy the app

1. Click **Deploy** at the top right, then **New deployment**.
2. Click the gear icon beside **Select type** and choose **Web app**.
3. Fill in:
   - **Description:** `Version 1.1.2`
   - **Execute as:** **Me**
   - **Who has access:** **Anyone**
4. Click **Deploy** and copy the **Web app URL** that ends with `/exec`. **This link is your app.**

"Anyone" means people can open the page without a Google login. They still see no data until you approve their device.

## Step 6: Register the first master

1. **Open the link on your own device right away, before you share it.**
2. Type a name for the device, such as `Owner phone`, and tap **Register device**.
3. The first device automatically becomes the **master**. A master approves other devices, changes settings and runs the yearly archive.

Tap **Load sample data** to look around. Remove it later under **More > Settings**.

**Put the app on your home screen:** open the link in Chrome on your phone, tap the three dots, then **Add to Home screen**.

---

## Add other people

1. Send them the link. They open it and type a device name.
2. On the master device, open **More > Devices**, tap the waiting device, and tap **Approve**. It can now view.
3. To let it add and change records, tap it again and choose **Allow editing**.

Under **More > Settings > New devices** you can choose what happens first:

- **Wait for approval** (recommended): new devices see nothing until you approve them.
- **View only**: new devices can view right away. Anyone who gets the link can then see your data, except fields marked *Private*.

## Change settings

Open **More > Settings** on a master device: app name, business name, logo, theme, currency, loan period, fine per day, and books per member. Changes work right away.

**Logo:** upload a PNG or JPG to Google Drive, open it, copy its link, and paste it into **Logo**. It is printed on PDF reports.

## Movement and 3D effects

Open **More > Effects**. The choice is kept on each device.

- **Automatic**: Medium on a phone, Full on a laptop
- **Off**: no movement at all
- **Medium**: the cat, the shelf and smooth pages
- **Full**: everything, including 3D books. Choose Medium if an older phone feels slow

## Change tables and fields

Open the spreadsheet (**More > Settings > Open spreadsheet**). Two tabs describe your app:

- **Tables**: one row for each table
- **Fields**: one row for each field in a table

**Example: add a shelf location to books.** In the tab **Fields**, fill in the first empty row:

| Table | Field | Type | Required | Options / Refers to | Show in list | Private |
|---|---|---|---|---|---|---|
| Books | Shelf | Text | No | | Yes | No |

Then tap **More > Settings > Apply changes** in the app. The new field appears in the form and in the list.

**Types you can use**

| Type | Use it for | Options / Refers to |
|---|---|---|
| Text | Names, short notes | |
| Long text | Longer notes | |
| Number | Quantities, prices | |
| Date | Dates | |
| Choice | A fixed list | The options, separated by commas: `Small, Medium, Large` |
| Reference | A record in another table | The name of that table: `Members` |

**Rules to remember**

- Rename a field or table in these two tabs, never in the heading or tab of the data itself.
- Leave the grey **Key** column alone. It fills itself in and links your data to the app.
- Removing a row in **Fields** only hides the field. The data stays in the spreadsheet.
- Fields the package needs, such as *Due date*, can be renamed but not removed.
- If something is wrong, *Apply changes* tells you what to fix, and the app keeps working as before.
- The first field of a table is its title in lists, so make it a name or title.

**Table types:** *List* is for things that stay, such as books. *Transactions* is for things that happen, such as loans. Only transactions are cleared by the yearly archive.

## Add many records at once

Paste them straight into the data tab, for example **Books**, below the last row. Leave **Code** empty. The app fills it in the next time it is opened.

## Yearly archive

From 1 January you can archive the past year under **More > Yearly archive**. The app first saves a full copy of the spreadsheet and the yearly report in Google Drive, then removes finished records. Books, members, open loans and unpaid fines stay.

---

## Update to a new version without changing the link

1. Make a copy of your spreadsheet first: **File > Make a copy**.
2. Write down any values you changed at the top of **Config**.
3. Replace the content of the changed files in the Apps Script editor, put your **Config** values back, and save.
4. Run **setup** again. It adds what is new and does not delete your data.
5. Click **Deploy > Manage deployments**, click the **pencil**, choose **New version** under **Version**, and click **Deploy**.

Do not choose *New deployment*. That creates a different link.

## Problems and solutions

| What you see | What to do |
|---|---|
| "This app is not set up yet" | Run `setup` (Step 4). |
| "This device is waiting for approval" | Approve it on a master device, then tap **Try again**. |
| The app asks for a device name again | The browser data was cleared, or private browsing is on. Register again and block the old device. |
| No master device is left | Open the spreadsheet, tab **Devices**, and choose `MASTER` in the column **Role** for your device. Make sure **Status** is `ACTIVE`. |
| "The column ... is missing" | Somebody changed a heading in the data tab. Type the old heading back. |
| Your change in the code does not show | Update the deployment (see above). |
| "Open in Drive" does not work for a colleague | Reports are stored in the owner's Drive. Use **Download** instead. |

## For advanced users

The `apps-script` folder works with [clasp](https://github.com/google/clasp). Create `.clasp.json` inside it with `{"scriptId":"YOUR_SCRIPT_ID","rootDir":"."}` and run `clasp push`. The file is listed in `.gitignore`, so it is never uploaded.

<!-- "Need help?" section: add it here once the contact details are filled in under HELP in apps-script/Config.js -->
