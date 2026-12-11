# Office Asset Register

A free asset management portal for a small office. It runs as a Google Apps Script web app and keeps all its data in one Google Sheet that you own. There is no server to rent and nothing to install.

It works on a computer and on a phone.

![Office Asset Register on a laptop and a phone](screenshots/hero.png)

## What it does

- **Asset register.** Every asset has a number, vendor, purchase date, price, category, make, model, serial number, status and attachments. Depreciable date, business cost and book value are worked out for you.
- **Detail fields per category.** Laptops and CPUs get processor, RAM, SSD, HDD and graphics. Phones get IMEI. You choose the fields for each category.
- **Masters.** Employees, departments, categories, vendors and makes fill every pick list, so nobody types the same name twice. Renaming an entry updates the assets that use it.
- **Fast assign and return.** Pick an employee, scan or type asset numbers, confirm once. Tick many assets in the list to assign, return or change status together.
- **Employee leaving.** Take back or transfer everything a person holds in one step and mark them as left.
- **Monthly audit.** Start an audit and walk desk to desk. Mark each asset Found, Damaged or Missing. Fix the register on the spot: replace an asset with a stock one, add one you find, or move one back to stock. Close the audit to get a report.
- **History.** Every assignment, transfer, return and status change is logged with the date and who did it.
- **Sign-in.** Each person has a username and password, with three roles: admin, staff and viewer.
- **QR labels and scanning.** Print QR labels on A4 sticker sheets and stick them on assets. Scan a label with the phone camera to open the asset, mark it Found during an audit, or add it to an assign list.
- **Import and export.** Import assets from Excel or CSV. Export the register and each audit as CSV.

| Audit from your phone | Assign many at once | Employee leaving | Asset details |
|---|---|---|---|
| ![](screenshots/audit.png) | ![](screenshots/assign.png) | ![](screenshots/leave.png) | ![](screenshots/asset.png) |

Screenshots use made-up sample data.

## Set it up (about five minutes)

1. Create a new Google Sheet.
2. Open **Extensions → Apps Script**.
3. Replace the contents of `Code.gs` with the `Code.gs` file from this repository.
4. Add an HTML file named exactly `Index` and paste in `Index.html`.
5. Press **Deploy → New deployment → Web app**. Set **Execute as** to *Me* and **Who has access** to *Anyone*. Authorize when asked.
6. Open the web app link once. It says nobody can sign in yet and creates a `Users` tab in the sheet.
7. In the `Users` tab, fill one row for yourself: a username, your name, `admin`, `yes`, and a password in **New Password**. Press **I have added it, check again** in the portal and sign in.
8. Press **Import an Excel file** and choose `sample-assets.csv` to try it, or your own list.

The link from step 5 is your portal. The sheet gets six tabs: `Assets`, `Movements`, `Audits`, `AuditChecks`, `Masters` and `Users`.

## Users and sign-in

Nobody sees any data without signing in. Every request is checked on the server, so hiding a button is never the only protection.

| Role | Can do |
|---|---|
| admin | Everything, including the Users screen and deleting assets |
| staff | Assign, return, audit, add and edit assets, edit masters |
| viewer | Look only |

- **Add people** from the **Users** screen in the portal (admins only). Give each person their username and starting password. They can change it from the button with their name at the top.
- **Forgotten password:** an admin presses **Reset password**. The person is signed out on every device.
- **Someone leaves:** press **Switch off**. They can no longer sign in.
- **Locked out of every admin account:** type a new password in the **New Password** column of the `Users` tab. It takes effect the next time the portal opens.
- Passwords are stored as salted hashes. A password typed into the sheet is hashed and cleared the next time the portal opens.
- After five wrong passwords, that username is blocked for ten minutes.
- A sign-in lasts 30 days on that device, or until the person signs out.

Anyone who can open the Google Sheet itself can still see all the data. Share the sheet only with people who should manage the system.

## QR labels

Labels are made for A4 sheets of 24 stickers, 3 across and 8 down. The default layout is 68 × 34 mm stickers, 3 mm between columns and 12 mm from the top; 3 × 68 + 2 × 3 = 210 mm, so the stickers reach the paper edges. Nothing is printed within 4 mm of a sticker's left and right edges, which keeps it clear of the area most printers cannot print. Change the margins and gaps under **Sticker sheet** in the print window to match your pack; they are remembered.

1. In **Assets**, press **Print labels** (or tick some assets first). Choose which assets, the label to start at on a part-used sheet, and a top line such as your company name.
2. Press **Make PDF** and print it with **Actual size** or **Scale 100%**. Never use "Fit to page".
3. First time: tick **Test print** and print one page on plain paper. Hold it against a sticker sheet. If the labels are off, set **Printer adjust** in millimetres; it is remembered.

Each label has a QR code holding the portal link for that asset, so any phone camera opens the asset straight away. Tick **Add a barcode line** for USB barcode scanners as well.

In the portal, the **Scan** button uses the camera:

- On the **Monthly audit** screen, every label you scan is marked Found. Keep scanning, desk to desk.
- In **Assign / return**, every label you scan is added to the list.
- Anywhere else, a scan opens the asset.

If the camera cannot start, take a photo of the label instead. USB barcode scanners also work in the Asset No box, the audit box and the assign list.

## Importing your own list

The first row must hold column names. `Asset No` and `Category` are required. These names are recognised:

`Asset No`, `Vendor`, `Purchase Date`, `Depreciable Life (months)`, `Depreciable Date`, `Purchase Price`, `Transport / Install`, `Category`, `Department`, `Employee`, `Status`, `Description`, `Make`, `Model`, `Serial No`, `Barcode`, `Remark`

Dates can be `2025-04-10` or `10/04/2025` (day first). Status is one of `In Service`, `In Stock`, `Under Repair`, `Discard`, `Lost`. Asset numbers already in the register are skipped.

## Updating to a newer version

Replace `Code.gs` and `Index` with the new files, then **Deploy → Manage deployments → edit → New version**. Your data stays in the sheet.

If you are updating from a version without sign-in, do steps 6 and 7 of the setup after updating.

## Good to know

- Attachments are saved in a Google Drive folder named "Asset Register Attachments" in the account that deployed the portal. The links open in Google Drive, so share that folder with people who need to open the files.
- The portal reloads data from the sheet every 25 seconds, so two people working together see each other's changes after a short delay.
- Do not edit the columns marked "do not edit" in the sheet. Other cells can be corrected by hand.
- Book value uses straight-line depreciation over the depreciable life.
- Amounts are shown in Indian rupees (₹). Change the `money` function in `Index.html` for another currency.

## License

MIT. See `LICENSE`.
