QC REPORT GENERATOR - GITHUB PAGES SETUP

1) Keep the files in this structure:

   index.html
   app.js
   templates/
      manifest.json
      [all original Excel template folders and files]

2) The manifest file must list each workbook using its relative path from the repository root.
   Example entry:
   {
     "category": "Earthing Rod",
     "name": "Earthing Rod",
     "file": "templates/Earthing Rod/Earthing Rod.xlsx"
   }

   The manifest can be either a JSON array or an object containing a "templates" array.

3) The original Excel files must be inside the templates folder. Do not rename them unless the same path is updated in manifest.json.

4) Open the GitHub repository Settings > Pages. Select Deploy from a branch, choose the main branch and /(root), then Save.

5) Open the published GitHub Pages URL. If the template list does not load, check that:
   - the file is named exactly manifest.json
   - it is located at templates/manifest.json
   - every file path in manifest.json matches the uploaded folder and file names, including spaces and capital letters

IMPORTANT NOTES
- Demo Report downloads the source template bytes without editing them.
- Automatic Report creates synthetic test readings and uses a SYNTHETIC_TEST filename. Never use it as an actual QC inspection record.
- Manual Report lets you edit existing populated non-formula cells in a fresh workbook copy. Formula cells are not edited.
- ExcelJS runs in the browser. Formula results may refresh when the downloaded workbook is opened in Excel.
- Always keep a backup of the original templates. This app does not upload or modify the original template files.
