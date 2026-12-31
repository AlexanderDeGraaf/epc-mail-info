# EP&C Mail Info

Read-only Outlook add-in. Shows references, dates, requests and attachments of the selected email with fixed rules. After a click, "Check with AI" sends the text of the email and its attachments to a Power Automate flow that the user connects. The address of that flow is kept in the browser storage of the user and is never in this repository. Attachments are read on the computer of the user. Results of checks and scans, and values that the user changed, are kept there for 7 days.

- `mailinfo.html`, `mailinfo.css`: the page and its style
- `js/`: the program. It starts in `main.js`
- `pdf/`: the PDF reader (pdf.js) with its licences
- `ocr/`: the reader for scans (Tesseract) with its licences
- `assets/`: icons

There is nothing to build: the browser reads these files as they are. All paths are relative, so to host this elsewhere, copy the files and change the web address in the Outlook manifest.

This repository is public. Never add emails, case data or credentials.
