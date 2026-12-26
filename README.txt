RATNADEEP SAREE STORE — LIVE STOCK WEB APP
Setup time: ~10 minutes. Free Google account only. No AI, no paid API.

STEP 1 — Create the Sheet
  1. Go to sheets.google.com -> Blank spreadsheet.
  2. Rename it "Ratnadeep Saree Store".

STEP 2 — Open the script editor
  1. Extensions -> Apps Script.
  2. Delete everything in the default "Code.gs" file.
  3. Paste in the entire contents of Code.gs (from this download).
  4. Find this line near the top:
        var OWNER_EMAIL = "OWNER_EMAIL_HERE@gmail.com";
     Replace it with the store owner's real Gmail address. Save (Ctrl+S).

STEP 3 — Add the page
  1. In the script editor, click the "+" next to Files -> HTML.
  2. Name it exactly:  Index   (Apps Script adds ".html" itself)
  3. Delete the placeholder content and paste in the entire contents of Index.html.
  4. Save (Ctrl+S).

STEP 4 — Deploy it as a live website
  1. Click "Deploy" (top right) -> "New deployment".
  2. Click the gear icon next to "Select type" -> choose "Web app".
  3. Execute as: Me.
     Who has access: "Anyone" (so the owner can open it from any device
     without a Google sign-in) or "Anyone with a Google account" if you'd
     rather it stayed slightly more private.
  4. Click "Deploy".
  5. The first time, Google will show an "unverified app" warning — this
     is normal for your own personal script, not a problem. Click
     "Advanced" -> "Go to <project name> (unsafe)" -> "Allow".
  6. Copy the Web app URL you're given. That link IS the website —
     bookmark it on the owner's phone/computer, or add it to the home
     screen like an app icon.

STEP 5 — Test it
  1. Open the URL, add a saree with a low opening stock and a reorder
     level above it (e.g. stock 3, reorder level 5) -> it should show
     "LOW STOCK" immediately and an email should land in the owner's inbox.
  2. Try "Sell" and "Restock" on a row and confirm the stock number and
     status update live.

IMPORTANT — updating the code later
  Saving in the script editor does NOT update the live URL by itself.
  After any future code change: Deploy -> Manage deployments -> pencil/
  edit icon on the existing deployment -> Version: "New version" -> Deploy.
  This keeps the same URL working with the new code.

WHAT THIS DOES AUTOMATICALLY (all formula/script logic, no AI):
  - GST rate picked by fabric type + price, same table discussed earlier
  - Stock updates the instant a sale or restock is logged
  - One low-stock/out-of-stock email per dip (won't spam repeatedly —
    resets only after the item is restocked above its reorder level)
  - Data lives in the "Products" tab of the Sheet itself — open the
    Sheet any time to see or export the raw data

WHAT'S NOT INCLUDED YET (can be added later, same free approach):
  - Login/password protection on the page
  - Printable GST invoices per sale (this version tracks stock/alerts;
    the billing-with-invoice workbook from earlier covers full GST bills)
