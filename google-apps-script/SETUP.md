# Google Sheets + Apps Script setup

The Apps Script source is in `google-apps-script/Code.gs`.

## Create the Google Sheet

1. Open [Google Apps Script](https://script.google.com/).
2. Create a new project named **Q-03 Clothing Issue Management**.
3. Open `google-apps-script/Code.gs` in this repository and copy its complete contents into the Apps Script editor, replacing the starter code.
4. In Apps Script, select the function **setupSpreadsheet** and click **Run**.
5. Review and approve Google's requested permissions.
6. After it finishes, open **Execution log**. The returned result / log contains the new Google Spreadsheet URL. You can also run **getSpreadsheetUrl** to retrieve it later.

The setup creates these tabs: soldier register, clothing types, requisitions, receipts, RQ recommendations, QM approvals, actual issues, stock movements, Clothing II returns, Clothing III returns, settings, and activity log.

Running `setupSpreadsheet` again will create missing tabs and headers without clearing existing records.

## Important

- This is the initial database structure and Apps Script helper layer, not yet the completed live application backend.
- Do not deploy the script as a public web app yet. Role-based access control and validation must be implemented and tested first.
- Clothing III fields are provisional until the exact required fields are confirmed.
- The dashboard totals are derived from stock movement rows. Stock movement rows must be recorded by the issue/receipt workflows when those are implemented.
