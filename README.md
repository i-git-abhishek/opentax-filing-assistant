# OpenTax Filing Assistant

A Google Sheets add-on that turns raw invoice data into a GST-portal-ready JSON return. No manual JSON formatting, no separate filing software.

This is the second module built under the **OpenTax** initiative (see the related [predictive cash-flow alert system](https://github.com/i-git-abhishek/Opentax-predictive-cashflow)), aimed at easing GST filing for small and medium businesses.

## What it does

Most businesses still prepare GST returns in spreadsheets before manually converting them into the JSON format the GST portal expects. That's a slow, error-prone step. This tool removes it entirely: fill in your invoice data using structured, validated templates, and export a compliant JSON file in one click, ready for direct upload to the GST portal.

It currently supports the core return sections:
- **B2B**: business-to-business invoices
- **B2CS**: business-to-consumer (small/summarized) invoices
- **CDNR**: credit/debit notes (registered)
- **HSN**: HSN/SAC-wise summary

The script automatically:
- Builds dropdown-validated templates for each section, so invalid entries (wrong tax rate, wrong UQC code, etc.) are caught at data-entry time, not after export
- Detects whether a supply is intra-state or inter-state from the recipient's place of supply vs. your GSTIN, and computes CGST/SGST or IGST accordingly
- Groups invoices and notes correctly by recipient GSTIN, matching the GST return schema
- Auto-detects the filing period from your invoice dates (or prompts you if it can't)
- Remembers your business GSTIN after the first run, so you don't re-enter it every time

## How to add this to your own workflow

1. **Open the Google Sheet you use for invoice tracking** (or create a new one).
2. Go to **Extensions → Apps Script**, delete any boilerplate code in the editor, and paste in the contents of [`Code.js`](./Code.js).
3. Create a new HTML file in the same Apps Script project named `DownloadUI`, and paste in the contents of [`DownloadUI.html`](./DownloadUI.html).
4. Save the project, then reload your Google Sheet.
5. A new **GST Tools** menu will appear in the Sheet's menu bar, with three options:
   - **1. Create Templates**: generates the `B2B_Data`, `B2CS_Data`, `CDNR_Data`, and `HSN_Data` sheets with validated dropdown columns
   - **2. Export JSON**: reads whatever data you've entered across those sheets and downloads a ready-to-upload `GST_Returns.json`
   - **⚙️ Reset GSTIN Settings**: clears your saved GSTIN if you need to file for a different business or re-enter it
6. On your first export, you'll be prompted once for your 15-digit GSTIN. After that, it's remembered for future exports on that sheet.
7. Fill in your invoice data in the generated template sheets, then run **Export JSON** whenever you're ready to file.

No installation outside Google Sheets is required. Everything runs inside Apps Script, so there's no separate app, server, or account to set up.

## Tech

Google Apps Script (V8 runtime), HTML/CSS/JS for the export UI, Google Sheets' built-in Data Validation and Properties Service for state and settings persistence.

## Future scope

Integrating this with the [predictive tax alert system](https://github.com/i-git-abhishek/Opentax-predictive-cashflow) so filing-ready data can flow directly from ongoing transaction tracking into a one-click export. This direction was suggested after showcasing both projects together.