# Oil Shop

Stock, purchase and daily sales for an oil shop, stored in Google Sheets.
Stock is split into Cell room, Glass store, Store and Others.

## Files

    index.html          Opens the Stock page
    Stock.html          View and update stock
    Purchase.html       Add purchases
    Sales.html          Record daily sales
    config.example.js   Template for config.js
    apps-script/Code.gs Google Apps Script backend

## Setup

1. Create a Google Sheet and an Apps Script project.
2. Paste `apps-script/Code.gs` into the project. Set `SHEET_LINK` and `APP_KEY`.
3. Deploy as a web app. Execute as **Me**, access **Anyone**.
4. Copy `config.example.js` to `config.js`. Add your web app URL and the same key.
5. Open `index.html`.

## Security

Never commit `config.js`, your key or your Sheet link. Anyone with the URL and key can change the data.
