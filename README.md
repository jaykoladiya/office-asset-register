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
5. Press **Deploy → New deployment → Web app**. Set **Execute as** to *Me* and **Who has access** to *Anyone with a Google account*. Authorize when asked.
6. Open the web app link. Press **Import an Excel file** and choose `sample-assets.csv` to try it, or your own list.

The link from step 5 is your portal. The sheet gets five tabs: `Assets`, `Movements`, `Audits`, `AuditChecks` and `Masters`.

## Who can use your portal

With the settings above, anyone who has the link and a Google account can view and edit, and each person types their name once in the "Your name" box.

To limit it to named people, deploy with **Execute as: User accessing the web app** and share the Google Sheet with those people as editors. Each of them sees a Google permission screen the first time.

## Importing your own list

The first row must hold column names. `Asset No` and `Category` are required. These names are recognised:

`Asset No`, `Vendor`, `Purchase Date`, `Depreciable Life (months)`, `Depreciable Date`, `Purchase Price`, `Transport / Install`, `Category`, `Department`, `Employee`, `Status`, `Description`, `Make`, `Model`, `Serial No`, `Barcode`, `Remark`

Dates can be `2025-04-10` or `10/04/2025` (day first). Status is one of `In Service`, `In Stock`, `Under Repair`, `Discard`, `Lost`. Asset numbers already in the register are skipped.

## Updating to a newer version

Replace `Code.gs` and `Index` with the new files, then **Deploy → Manage deployments → edit → New version**. Your data stays in the sheet.

## Good to know

- Attachments are saved in a Google Drive folder named "Asset Register Attachments" in the account that deployed the portal. Share that folder with people who need to open the files.
- The portal reloads data from the sheet every 25 seconds, so two people working together see each other's changes after a short delay.
- Do not edit the columns marked "do not edit" in the sheet. Other cells can be corrected by hand.
- Book value uses straight-line depreciation over the depreciable life.
- Amounts are shown in Indian rupees (₹). Change the `money` function in `Index.html` for another currency.

## License

MIT. See `LICENSE`.
