BABY HUEY — AUTOMATIC PER-PROJECT SPREADSHEETS

Every client submission creates automatically:
1. A project folder in Google Drive with the client's reference images.
2. A PRIVATE Internal Cost Sheet for that project only.
3. A SEPARATE PRIVATE Client Quotation spreadsheet in draft status.
4. A row in the Producer Master Register containing both spreadsheet links.

WHY TWO SEPARATE FILES
- Internal Cost Sheet contains working hours, production days, stage-by-stage internal budgets, operational costs, rush fee, complexity override and Producer notes.
- Client Quotation contains client-facing scope and estimated prices only.
- Never share the Internal Cost Sheet with the client.
- The Client Quotation is created automatically but is NOT shared automatically. Producer must review it, approve scope/price/terms, then share its link or export PDF. The quotation uses IMPORTRANGE to pull only selected adjusted cost cells from the private internal sheet; owner must click Allow access once.
- This is a quotation/estimate, not a tax invoice or receipt.

ONE-TIME SETUP
1. Sign in to https://script.google.com/ with the Google account that should own the files.
2. Create a New Apps Script project.
3. Replace starter code with Code.gs.
4. Save and run setupBabyHueyEstimator().
5. Approve Google Sheets and Drive permissions.
6. Open the execution log and save the Master Register and Projects folder URLs.

DEPLOY WEB APP
1. Deploy > New deployment > Web app.
2. Execute as: Me.
3. Who has access: Anyone (needed for the public GitHub Pages form).
4. Deploy and copy the URL ending /exec. Treat it as a public receiving endpoint.

CONNECT WEBSITE
1. Open project-estimator/index.html.
2. Find const SHEETS_WEB_APP_URL=''
3. Paste the Apps Script /exec URL between the quotes.
4. Upload the updated HTML to the GitHub Pages repository.

PRODUCER WORKFLOW
1. Open the Master Register and find the project row.
2. Open Internal Cost Sheet URL to review the breakdown.
3. Change yellow cell B8, Producer Visual Complexity Override, if the client's rating is wrong.
4. Buka Client Quotation sekali sebagai pemilik file, lalu klik Allow access pada prompt IMPORTRANGE. Setelah itu, nilai quotation akan mengikuti angka adjusted di Internal Cost Sheet secara otomatis.
5. Review Client Quotation, finalisasi payment terms, schedule, validity dan scope.
6. Hanya setelah itu bagikan link Client Quotation atau export PDF ke klien.

SECURITY / LIMITATIONS
- The two spreadsheets are separate so internal costs are not exposed when sharing the quotation.
- Neither spreadsheet is automatically shared with the client.
- The browser uses no-cors to submit to Apps Script and cannot read the response URLs. Producer finds them in the Master Register; the WhatsApp brief carries the Submission ID.
- Uploaded reference images live in the private per-project Drive folder. Check Drive sharing before sharing any image links.
- Public submissions can create files in the owner's Drive. Monitor submissions and rotate the deployment URL if abused.


KETENTUAN ESTIMASI TERBARU
- Full HD 1080p sudah termasuk dalam harga dasar.
- Upgrade 2K dikenakan tambahan 10% dari subtotal jasa produksi.
- Upgrade 4K UHD dikenakan tambahan 25% dari subtotal jasa produksi.
- Multiple formats dikenakan tambahan 35% dari subtotal jasa produksi (misalnya beberapa rasio/aspect ratio atau format output). Pilihan ini bersifat alternatif, bukan ditumpuk dengan upgrade 2K/4K.
- Termasuk 3 ronde revisi + quality control. Revisi di atas 3 ronde dikenakan Rp750.000 per ronde tambahan.
- Biaya resolusi dihitung dari subtotal jasa produksi dan ikut menyesuaikan jika Producer mengubah Visual Complexity Override di Internal Cost Sheet.
