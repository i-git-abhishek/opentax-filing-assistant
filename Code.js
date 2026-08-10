/**
 * PHASE 0: UI and Scaffolding
 * Generates B2B, B2CS, CDNR, and HSN templates with Data Validation.
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('GST Tools')
      .addItem('1. Create Templates', 'setupTemplates') 
      .addSeparator()
      .addItem('2. Export JSON', 'exportToJson') 
      .addSeparator()
      .addItem('⚙️ Reset GSTIN Settings', 'resetSettings') 
      .addToUi();
}

function resetSettings() {
  PropertiesService.getDocumentProperties().deleteProperty('USER_GSTIN');
  SpreadsheetApp.getUi().alert("Settings cleared! You will be asked to enter your GSTIN on your next export.");
}

function setupTemplates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // --- Define Validation Rules ---
  const ynRule = SpreadsheetApp.newDataValidation().requireValueInList(['Y', 'N'], true).setAllowInvalid(false).build();
  const rateRule = SpreadsheetApp.newDataValidation().requireValueInList(['0', '0.1', '0.25', '1.5', '3', '5', '12', '18', '28'], true).setAllowInvalid(false).build();
  const cdRule = SpreadsheetApp.newDataValidation().requireValueInList(['C', 'D'], true).setAllowInvalid(false).build();
  const invTypeRule = SpreadsheetApp.newDataValidation().requireValueInList(['Regular', 'SEZ Supplies with Payment', 'SEZ Supplies without Payment', 'Deemed Exp', 'Intra-State supplies attracting IGST'], true).setAllowInvalid(false).build();
  const b2csTypeRule = SpreadsheetApp.newDataValidation().requireValueInList(['OE', 'E-Commerce'], true).setAllowInvalid(false).build();
  const uqcRule = SpreadsheetApp.newDataValidation().requireValueInList(['BOX', 'BTL', 'CAN', 'DOZ', 'GMS', 'KGS', 'LTR', 'MTR', 'NOS', 'PAC', 'PCS', 'PRS', 'QTL', 'ROL', 'SET', 'SQF', 'SQM', 'TON', 'OTH'], true).setAllowInvalid(false).build();

  // --- 1. Setup B2B Sheet ---
  const b2bSheetName = "B2B_Data";
  let b2bSheet = ss.getSheetByName(b2bSheetName);
  if (!b2bSheet) b2bSheet = ss.insertSheet(b2bSheetName);
  else b2bSheet.clear();

  const b2bHeaders = [
    "GSTIN/UIN of Recipient", "Receiver Name", "Invoice Number", 
    "Invoice Date", "Invoice Value", "Place Of Supply", 
    "Reverse Charge", "Invoice Type", "Rate", "Taxable Value"
  ];
  b2bSheet.getRange(1, 1, 1, b2bHeaders.length).setValues([b2bHeaders]).setFontWeight("bold").setBackground("#d9ead3");
  b2bSheet.setFrozenRows(1);
  b2bSheet.autoResizeColumns(1, b2bHeaders.length);
  b2bSheet.getRange(2, 7, 999, 1).setDataValidation(ynRule); 
  b2bSheet.getRange(2, 8, 999, 1).setDataValidation(invTypeRule); 
  b2bSheet.getRange(2, 9, 999, 1).setDataValidation(rateRule); 

  // --- 2. Setup B2CS Sheet ---
  const b2csSheetName = "B2CS_Data";
  let b2csSheet = ss.getSheetByName(b2csSheetName);
  if (!b2csSheet) b2csSheet = ss.insertSheet(b2csSheetName);
  else b2csSheet.clear();

  const b2csHeaders = [
    "Type", "Place Of Supply", "Rate", 
    "Taxable Value", "Cess Amount", "E-Commerce GSTIN"
  ];
  b2csSheet.getRange(1, 1, 1, b2csHeaders.length).setValues([b2csHeaders]).setFontWeight("bold").setBackground("#fff2cc");
  b2csSheet.setFrozenRows(1);
  b2csSheet.autoResizeColumns(1, b2csHeaders.length);
  b2csSheet.getRange(2, 1, 999, 1).setDataValidation(b2csTypeRule);
  b2csSheet.getRange(2, 3, 999, 1).setDataValidation(rateRule); 

  // --- 3. Setup CDNR Sheet ---
  const cdnrSheetName = "CDNR_Data";
  let cdnrSheet = ss.getSheetByName(cdnrSheetName);
  if (!cdnrSheet) cdnrSheet = ss.insertSheet(cdnrSheetName);
  else cdnrSheet.clear();

  const cdnrHeaders = [
    "GSTIN/UIN of Recipient", "Receiver Name", "Note Number", 
    "Note Date", "Note Type (C/D)", "Place Of Supply", 
    "Reverse Charge", "Note Value", "Rate", "Taxable Value"
  ];
  cdnrSheet.getRange(1, 1, 1, cdnrHeaders.length).setValues([cdnrHeaders]).setFontWeight("bold").setBackground("#cfe2f3");
  cdnrSheet.setFrozenRows(1);
  cdnrSheet.autoResizeColumns(1, cdnrHeaders.length);
  cdnrSheet.getRange(2, 5, 999, 1).setDataValidation(cdRule); 
  cdnrSheet.getRange(2, 7, 999, 1).setDataValidation(ynRule); 
  cdnrSheet.getRange(2, 9, 999, 1).setDataValidation(rateRule);

  // --- 4. Setup HSN Sheet ---
  const hsnSheetName = "HSN_Data";
  let hsnSheet = ss.getSheetByName(hsnSheetName);
  if (!hsnSheet) hsnSheet = ss.insertSheet(hsnSheetName);
  else hsnSheet.clear();

  const hsnHeaders = [
    "HSN/SAC", "Description", "UQC", "Total Quantity", 
    "Total Value", "Taxable Value", "Integrated Tax", 
    "Central Tax", "State/UT Tax", "Cess Amount"
  ];
  hsnSheet.getRange(1, 1, 1, hsnHeaders.length).setValues([hsnHeaders]).setFontWeight("bold").setBackground("#eaddf6"); // Light Purple
  hsnSheet.setFrozenRows(1);
  hsnSheet.autoResizeColumns(1, hsnHeaders.length);
  hsnSheet.getRange(2, 3, 999, 1).setDataValidation(uqcRule); // Column C: UQC

  SpreadsheetApp.getUi().alert("Templates created successfully with Data Validation dropdowns.");
}

/**
 * PHASE 1, 2, 3 & 4: Core Engine
 * Reads data from B2B, B2CS, CDNR, and HSN sheets.
 */
function exportToJson() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const b2bSheet = ss.getSheetByName("B2B_Data");
  const b2csSheet = ss.getSheetByName("B2CS_Data");
  const cdnrSheet = ss.getSheetByName("CDNR_Data");
  const hsnSheet = ss.getSheetByName("HSN_Data");
  const ui = SpreadsheetApp.getUi();
  
  if (!b2bSheet && !b2csSheet && !cdnrSheet && !hsnSheet) {
    ui.alert("Error: No data sheets found. Please run 'Create Templates' first.");
    return;
  }

  // --- DYNAMIC GSTIN SETUP ---
  const documentProperties = PropertiesService.getDocumentProperties();
  let SUPPLIER_GSTIN = documentProperties.getProperty('USER_GSTIN');

  if (!SUPPLIER_GSTIN) {
    const response = ui.prompt(
      'Welcome to OpenTax', 
      'Please enter your 15-digit Business GSTIN:', 
      ui.ButtonSet.OK_CANCEL
    );
    if (response.getSelectedButton() === ui.Button.OK) {
      const userInput = response.getResponseText().trim().toUpperCase();
      if (userInput.length === 15) {
        SUPPLIER_GSTIN = userInput;
        documentProperties.setProperty('USER_GSTIN', SUPPLIER_GSTIN);
      } else {
        ui.alert("Error: GSTIN must be exactly 15 characters.");
        return; 
      }
    } else { return; }
  }

  const supplierStateCode = SUPPLIER_GSTIN.substring(0, 2);
  let financialPeriod = "";
  
  let finalB2BArray = [];
  let finalB2CSArray = [];
  let finalCDNRArray = [];
  let finalHSNArray = [];

  // --- PROCESS B2B ---
  if (b2bSheet) {
    const b2bData = b2bSheet.getDataRange().getValues();
    if (b2bData.length > 1) {
      const b2bMap = {};          
      b2bData.slice(1).forEach(row => {
        const [gstinRaw, receiverName, invNum, invDate, invValue, posRaw, reverseChargeRaw, invType, rate, taxableValue] = row;
        if (!financialPeriod && invDate) financialPeriod = Utilities.formatDate(new Date(invDate), ss.getSpreadsheetTimeZone(), "MMyyyy");
        if (!gstinRaw || !invNum) return; 

        const gstin = String(gstinRaw).toUpperCase().trim();
        const reverseCharge = String(reverseChargeRaw).toUpperCase().trim();
        const pos = String(posRaw).padStart(2, '0');

        if (!b2bMap[gstin]) b2bMap[gstin] = { ctin: gstin, inv: [] };
        let invoice = b2bMap[gstin].inv.find(i => i.inum === String(invNum));
        if (!invoice) {
          invoice = {
            inum: String(invNum),
            idt: Utilities.formatDate(new Date(invDate), ss.getSpreadsheetTimeZone(), "dd-MM-yyyy"),
            val: Number(invValue),
            pos: pos,
            rchrg: reverseCharge,
            inv_typ: String(invType),
            itms: []
          };
          b2bMap[gstin].inv.push(invoice);
        }

        const txval = Number(taxableValue), rt = Number(rate);
        let itemDetail = { txval: txval, rt: rt };
        if (pos === supplierStateCode) {
          itemDetail.camt = Number(((txval * rt) / 200).toFixed(2));
          itemDetail.samt = itemDetail.camt;
        } else {
          itemDetail.iamt = Number(((txval * rt) / 100).toFixed(2));
        }
        invoice.itms.push({ num: invoice.itms.length + 1, itm_det: itemDetail });
      });
      finalB2BArray = Object.values(b2bMap);
    }
  }

  // --- PROCESS B2CS ---
  if (b2csSheet) {
    const b2csData = b2csSheet.getDataRange().getValues();
    if (b2csData.length > 1) {
      b2csData.slice(1).forEach(row => {
        const [typeRaw, posRaw, rateRaw, txvalRaw, cessRaw, etinRaw] = row;
        if (!typeRaw || !posRaw) return;

        const pos = String(posRaw).padStart(2, '0');
        const txval = Number(txvalRaw), rt = Number(rateRaw), csamt = Number(cessRaw) || 0;
        const typ = String(typeRaw).toUpperCase().includes("E-COMMERCE") ? "E" : "OE";
        const sply_ty = pos === supplierStateCode ? "INTRA" : "INTER";

        let b2csItem = { sply_ty: sply_ty, rt: rt, typ: typ, pos: pos, txval: txval };
        if (csamt > 0) b2csItem.csamt = csamt;
        if (typ === "E" && etinRaw) b2csItem.etin = String(etinRaw).toUpperCase().trim();

        if (sply_ty === "INTRA") {
          b2csItem.camt = Number(((txval * rt) / 200).toFixed(2));
          b2csItem.samt = b2csItem.camt;
        } else {
          b2csItem.iamt = Number(((txval * rt) / 100).toFixed(2));
        }
        finalB2CSArray.push(b2csItem);
      });
    }
  }

  // --- PROCESS CDNR ---
  if (cdnrSheet) {
    const cdnrData = cdnrSheet.getDataRange().getValues();
    if (cdnrData.length > 1) {
      const cdnrMap = {};
      cdnrData.slice(1).forEach(row => {
        const [gstinRaw, receiverName, ntNum, ntDate, ntType, posRaw, reverseChargeRaw, ntValue, rate, taxableValue] = row;
        if (!financialPeriod && ntDate) financialPeriod = Utilities.formatDate(new Date(ntDate), ss.getSpreadsheetTimeZone(), "MMyyyy");
        if (!gstinRaw || !ntNum) return;

        const gstin = String(gstinRaw).toUpperCase().trim();
        const reverseCharge = String(reverseChargeRaw).toUpperCase().trim();
        const pos = String(posRaw).padStart(2, '0');
        const ntty = String(ntType).toUpperCase().charAt(0); 

        if (!cdnrMap[gstin]) cdnrMap[gstin] = { ctin: gstin, nt: [] };
        let note = cdnrMap[gstin].nt.find(n => n.nt_num === String(ntNum));
        if (!note) {
          note = {
            nt_num: String(ntNum),
            nt_dt: Utilities.formatDate(new Date(ntDate), ss.getSpreadsheetTimeZone(), "dd-MM-yyyy"),
            ntty: ntty,
            val: Number(ntValue),
            pos: pos,
            rchrg: reverseCharge,
            itms: []
          };
          cdnrMap[gstin].nt.push(note);
        }

        const txval = Number(taxableValue), rt = Number(rate);
        let itemDetail = { txval: txval, rt: rt };
        if (pos === supplierStateCode) {
          itemDetail.camt = Number(((txval * rt) / 200).toFixed(2));
          itemDetail.samt = itemDetail.camt;
        } else {
          itemDetail.iamt = Number(((txval * rt) / 100).toFixed(2));
        }
        note.itms.push({ num: note.itms.length + 1, itm_det: itemDetail });
      });
      finalCDNRArray = Object.values(cdnrMap);
    }
  }

  // --- PROCESS HSN ---
  if (hsnSheet) {
    const hsnData = hsnSheet.getDataRange().getValues();
    if (hsnData.length > 1) {
      hsnData.slice(1).forEach((row, index) => {
        const [hsn, desc, uqc, qty, val, txval, iamt, camt, samt, csamt] = row;
        
        // Skip empty rows
        if (!hsn) return; 

        finalHSNArray.push({
          num: index + 1, // HSN schema strictly requires a sequential index number
          hsn_sc: String(hsn),
          desc: String(desc || ""),
          uqc: String(uqc || "OTH").toUpperCase().trim(),
          qty: Number(qty || 0),
          val: Number(val || 0),
          txval: Number(txval || 0),
          iamt: Number(iamt || 0),
          camt: Number(camt || 0),
          samt: Number(samt || 0),
          csamt: Number(csamt || 0)
        });
      });
    }
  }

  // --- FINAL BUILD & EXPORT ---
  if (finalB2BArray.length === 0 && finalB2CSArray.length === 0 && finalCDNRArray.length === 0 && finalHSNArray.length === 0) {
    ui.alert("No valid data found in any sheets to export.");
    return;
  }

  if (!financialPeriod) {
    const fpResponse = ui.prompt(
      'Financial Period Required',
      'No dated invoices found to auto-detect the month. \n\nPlease manually enter the Financial Period (MMYYYY):',
      ui.ButtonSet.OK_CANCEL
    );
    if (fpResponse.getSelectedButton() === ui.Button.OK) {
      const enteredFp = fpResponse.getResponseText().trim();
      if (/^\d{6}$/.test(enteredFp)) {
        financialPeriod = enteredFp;
      } else {
        ui.alert("Error: Financial Period must be exactly 6 digits (MMYYYY). Export canceled.");
        return; 
      }
    } else { return; }
  }

  const finalJson = {
    gstin: SUPPLIER_GSTIN,
    fp: financialPeriod, 
    version: "GST3.2.0",
    hash: "hash"
  };

  if (finalB2BArray.length > 0) finalJson.b2b = finalB2BArray;
  if (finalB2CSArray.length > 0) finalJson.b2cs = finalB2CSArray;
  if (finalCDNRArray.length > 0) finalJson.cdnr = finalCDNRArray;
  
  // HSN requires being nested inside a "data" object
  if (finalHSNArray.length > 0) finalJson.hsn = { data: finalHSNArray };

  const jsonString = JSON.stringify(finalJson, null, 2);
  const htmlTemplate = HtmlService.createTemplateFromFile('DownloadUI');
  htmlTemplate.jsonPayload = jsonString;

  const htmlOutput = htmlTemplate.evaluate().setTitle('Exporting JSON...');
  ui.showSidebar(htmlOutput);
}