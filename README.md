# Certificate Maker

A simple web app for creating certificates in bulk. Upload a participant spreadsheet and a certificate design, position the details on the design, and download all generated certificates in one ZIP file.

## How to use

1. Open the website.
2. Upload a registration excel sheet.
3. Make sure the spreadsheet contains these column headers:

   | Column | Description |
   | --- | --- |
   | `name` | Participant's name |
   | `email` | Participant's email |
   | `year` | Participant's year |
   | `branch` | Participant's branch |

4. Upload the certificate design image.
5. Choose which participant details should appear on the certificate.
6. Drag the visible sample text on the preview to position each field.
7. Select a field to adjust its text size, alignment, and colour.
8. Click **Create certificates**. The app downloads a ZIP file containing one PDF certificate for each included participant.

## Helpful notes

- The first worksheet is used when you upload an Excel workbook.
- Blank spreadsheet rows are ignored.
- Possible duplicate entries are detected. Duplicate rows are excluded by default, but you can include them from the participant list.
- You can include or exclude individual participants using the checkboxes.
- The generated PDF page orientation is selected automatically based on the uploaded design image.

## Built with

- React
- jsPDF
- JSZip
- SheetJS (`xlsx`)
