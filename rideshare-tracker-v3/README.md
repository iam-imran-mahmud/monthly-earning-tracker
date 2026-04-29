# April 2026 Rideshare Tracker v3

Minimal static webpage for entering April 2026 rideshare data and exporting the updated Excel workbook.

## Files

- `index.html` - the webpage
- `styles.css` - minimal styling
- `app.js` - workbook input/export logic
- `a2026.xlsx` - Excel template used by the page

## How to use

1. Open the site.
2. Enter daily rideshare values and monthly costs.
3. Click `Download XLSX`.
4. Open the downloaded workbook in Excel or Google Sheets.

The page saves entries in your browser with `localStorage`, so your typed entries stay available on the same device/browser until you reset app data.

## GitHub Pages

Upload this folder to a GitHub repository and enable GitHub Pages for the branch/folder that contains `index.html`.

GitHub Pages is static hosting, so it cannot silently overwrite the XLSX file in your repository or on your computer. This app updates the workbook in your browser and downloads a new `.xlsx` file.
