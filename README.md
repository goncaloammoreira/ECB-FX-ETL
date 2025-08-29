# ECB-FX-ETL

ECB Exchange Rate Importer for Google Sheets 🇪🇺
This Google Apps Script project automatically fetches daily and historical exchange rates from the European Central Bank (ECB) and imports them into a Google Sheet. It's designed to be efficient, easy to use, and prevents duplicate data from being added.

Features
Daily Updates: A custom menu allows you to fetch the latest exchange rates with a single click.

Historical Data: A separate function can be used to pull a full history of rates from the ECB, perfect for populating a new sheet.

Smart Duplicate Prevention: The script first checks the most recent row in your sheet for the latest date from the ECB. This makes it incredibly fast for daily use. If a date is missing, it performs a more thorough check to ensure no data is duplicated.

Custom Menu: A user-friendly menu is added to your Google Sheet's toolbar, making the script easy to access and run without navigating the script editor.

Setup
To get this script running, you will need a Google Account. Follow these steps to set up the project:

1. Create a New Google Sheet
First, open your browser and create a new Google Sheet. You can do this by going to sheets.new.

2. Open the Apps Script Editor
In your new sheet, go to the menu bar and click Extensions > Apps Script. This will open a new tab with the script editor.

3. Add the Code Files
The project consists of two files: Code.gs (the main script) and appsscript.json (the manifest file).

A. Code.gs
Delete any existing code in the editor and copy-paste the code below into the Code.gs file.

4. Save and Authorize
Click the Save project button (the floppy disk icon). The first time you run this script, Google will ask for permission to access your Google Sheet and to connect to an external service (the ECB). You will need to grant these permissions.

How to Use
Once the script is set up and authorized, you can run it directly from your Google Sheet.

Open your Google Sheet.

Click on the new Exchange Rates 💰 menu in the toolbar.

Select one of the following options:

Fetch Today's Rates: This is for daily use. It will get the latest available exchange rates from the ECB and add them as a new row at the top of your sheet.

Fetch Historical Data: Use this to fill your spreadsheet with all the historical data available from the ECB. The script will handle batching and will not add any duplicate dates.

Troubleshooting
Error Cannot call SpreadsheetApp.getUi(): This error occurs if you try to run the script from an automated trigger (like a time-based trigger). The script is designed to handle this by logging the message instead of showing an alert, so you can still use triggers for automation.

Permissions: If the script fails to run, you might need to grant it the necessary permissions again. Check the Executions log (the clock icon on the left) for more information on the error.

PS: you can set a daily trigger for 6pm in Frankfurt, by then you have automated FX rates.