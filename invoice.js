function generateStyledInvoiceBatch() { 
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("july-25");
  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  const dateIndex = headers.indexOf("date started");
  const studentIndex = headers.indexOf("Student Name");
  const tutorIndex = headers.indexOf("Tutor");
  const clientIndex = headers.indexOf("Client Name");
  const subjectIndex = headers.indexOf("Subject Name");
  const unitIndex = headers.indexOf("Units");
  const rateIndex = headers.indexOf("unit rate");
  const addressIndex = headers.indexOf("client address");
  const postalIndex = headers.indexOf("postal code");
  const emailIndex = headers.indexOf("email");

  const invoiceMap = {};
  const studentsOrder = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const student = row[studentIndex];
    if (!invoiceMap[student]) {
      invoiceMap[student] = {
        tutors: new Set(),
        client: row[clientIndex],
        address: row[addressIndex],
        postcode: row[postalIndex],
        email: row[emailIndex],
        totalUnits: 0,
        items: {},
        date: row[dateIndex],
      };
      studentsOrder.push(student);
    }
    invoiceMap[student].tutors.add(row[tutorIndex]);
    const itemKey = `${row[subjectIndex]}-${row[rateIndex]}`;
    if (!invoiceMap[student].items[itemKey]) {
      invoiceMap[student].items[itemKey] = {
        subject: row[subjectIndex],
        units: 0,
        rate: Number(row[rateIndex])
      };
    }
    invoiceMap[student].items[itemKey].units += Number(row[unitIndex]);
    invoiceMap[student].totalUnits += Number(row[unitIndex]);
  }

  const props = PropertiesService.getScriptProperties();
  let lastInvoiceNumber = parseInt(props.getProperty("lastInvoiceNumber")) || 0;
  let lastStudentIndex = parseInt(props.getProperty("lastStudentIndex")) || 0;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const folder = getOrCreateInvoicesFolder();

  const batchSize = 10;
  const endIndex = Math.min(lastStudentIndex + batchSize, studentsOrder.length);

  if (lastStudentIndex >= studentsOrder.length) {
    SpreadsheetApp.getUi().alert("All invoices have already been generated.");
    return;
  }

  for (let idx = lastStudentIndex; idx < endIndex; idx++) {
    const student = studentsOrder[idx];
    const { tutors, client, totalUnits, items, date, address, postcode, email } = invoiceMap[student];
    const tutorNames = Array.from(tutors).join(", ");
    const invoiceSheetName = `${student}-Invoice`;

    const existingSheet = ss.getSheetByName(invoiceSheetName);
    if (existingSheet) ss.deleteSheet(existingSheet);
    const invoiceSheet = ss.insertSheet(invoiceSheetName);
    insertLogo(invoiceSheet);

    invoiceSheet.getRange("E2").setValue("Suite #12/3d, Docklands Business Center,").setHorizontalAlignment("right").setFontSize(18);
    invoiceSheet.getRange("E3").setValue("10-16 Tiller Road, London, E14 8PX").setHorizontalAlignment("right").setFontSize(18);
    invoiceSheet.getRange("E4").setValue("WhatsApp: +44 759 8419 841").setHorizontalAlignment("right").setFontSize(18);

    invoiceSheet.insertRowsAfter(4, 5);
    const invoiceNumber = "INV" + Math.floor(Math.random() * 10000).toString().padStart(4, "0");

    let invoiceColIndex = headers.indexOf("Invoice Number");
    if (invoiceColIndex === -1) {
      invoiceColIndex = headers.length;
      sheet.getRange(1, invoiceColIndex + 1).setValue("Invoice Number");
    }

    for (let i = 1; i < data.length; i++) {
      if (data[i][studentIndex] === student) {
        sheet.getRange(i + 1, invoiceColIndex + 1).setValue(invoiceNumber);
      }
    }

    invoiceSheet.getRange("D14").setValue("Invoice #").setFontSize(18);
    invoiceSheet.getRange("E14").setValue(invoiceNumber).setHorizontalAlignment("right").setFontSize(18);
    invoiceSheet.getRange("A11").setValue("Invoice").setFontWeight("bold").setFontSize(22);
    invoiceSheet.getRange("A12").setValue(`Submitted on ${new Date().toLocaleDateString()}`).setFontSize(18);

    invoiceSheet.getRange("A14").setValue("Invoice for:").setFontSize(18);
    invoiceSheet.getRange("A16").setValue("Student name: " + student).setFontSize(18);
    invoiceSheet.getRange("A15").setValue("Client name: " + client).setFontSize(18);
    invoiceSheet.getRange("A17").setValue("Tutor(s): " +tutorNames).setFontSize(18).setWrap(false);
    invoiceSheet.getRange("A18").setValue(address).setFontSize(18);
    invoiceSheet.getRange("A19").setValue(postcode).setFontSize(18);

    invoiceSheet.getRange("D15").setValue("Due date").setFontSize(18);
    const dueDate = new Date();
    dueDate.setDate(dueDate.getDate() + 10);
    invoiceSheet.getRange("E15").setValue(dueDate).setFontSize(18);
    
    invoiceSheet.getRange("D16").setValue("Total hours").setFontSize(18);
    invoiceSheet.getRange("E16").setValue(totalUnits).setFontSize(18);

    invoiceSheet.getRange("A20:E20").setValues([["Description", "", "Hours", "Rate/Hour", "Total"]])
      .setFontWeight("bold").setBackground("#089e9e").setHorizontalAlignment("center").setFontSize(18);

    let row = 21;
    let subtotal = 0;

    for (const key in items) {
      const item = items[key];
      const total = item.units * item.rate;
      subtotal += total;
      invoiceSheet.getRange(`A${row}:E${row}`).setFontSize(17).setHorizontalAlignment("center").setValues([[
        item.subject,
        "",
        item.units,
        `£${item.rate.toFixed(2)}`,
        `£${total.toFixed(2)}`
      ]]);
      row++;
    }

    invoiceSheet.getRange(`A${row - 1}:E${row - 1}`).setBorder(false, false, true, false, false, false, "#089e9e", SpreadsheetApp.BorderStyle.SOLID);
    row++;
    const subtotalRow = row++;
    invoiceSheet.getRange(`C${subtotalRow}`).setValue("Amount before due date:").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(18);
    invoiceSheet.getRange(`E${subtotalRow}`).setValue(`£${subtotal.toFixed(2)}`).setFontWeight("bold").setHorizontalAlignment("center").setFontSize(18);

    const lateFee = subtotal * 0.1;
    invoiceSheet.getRange(`C${row}`).setValue("Amount after due date (10% late fee):").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(18);
    invoiceSheet.getRange(`E${row}`).setValue(`£${(subtotal + lateFee).toFixed(2)}`).setFontWeight("bold").setHorizontalAlignment("center").setFontSize(18);
    row += 3;
    invoiceSheet.getRange(`E${row++}`).setValue(" Please reference " + invoiceNumber + " when making your payment").setHorizontalAlignment("right").setFontSize(18);

    row += 14;
    invoiceSheet.getRange(`A${row++}`).setValue("Bank details").setFontWeight("bold").setFontSize(18);
    invoiceSheet.getRange(`A${row++}`).setValue("Name: Eximus Trading Limited").setFontSize(18);
    invoiceSheet.getRange(`A${row++}`).setValue("Bank Name: Wise").setFontSize(18);
    invoiceSheet.getRange(`A${row++}`).setValue("Account Type: Business").setFontSize(18);
    invoiceSheet.getRange(`A${row++}`).setValue("Account Number: 89976149").setFontSize(18);
    invoiceSheet.getRange(`A${row++}`).setValue("Sort Code: 23-08-01").setFontSize(18);
    invoiceSheet.getRange(`A${row++}`).setValue("IBAN: GB03 TRWI 2308 0189 9761 49").setFontSize(18);
    invoiceSheet.getRange(`A${row++}`).setValue("SWIFT/BIC: TRWIGB2L").setFontSize(18);
    invoiceSheet.getRange(`A${row++}`).setValue("Bank Address: 56 Shoreditch High Street, London, E1 6JJ").setFontSize(18);

    row -= 5;
    invoiceSheet.getRange(`E${row++}`).setValue("Payment terms").setFontWeight("bold").setHorizontalAlignment("right").setFontSize(18);
    invoiceSheet.getRange(`E${row++}`).setValue("- Payments may be made via bank transfer").setHorizontalAlignment("right").setFontSize(18);
    invoiceSheet.getRange(`E${row++}`).setValue("- Payment is due within 10 days of invoice date").setHorizontalAlignment("right").setFontSize(18);
    invoiceSheet.getRange(`E${row++}`).setValue("- 10% late fee is applicable on payments after due date").setHorizontalAlignment("right").setFontSize(18);
    invoiceSheet.getRange(`E${row++}`).setValue("- Contact support@eximuseducation.com for any queries").setHorizontalAlignment("right").setFontSize(18);

        invoiceSheet.getRange("A68").setFormula('=HYPERLINK("https://wa.link/9a80jo", "TAP HERE TO AVAIL")')
  .setFontSize(26)
  .setFontWeight("normal")
  .setFontColor("black")
  .setHorizontalAlignment("Right");

  invoiceSheet.getRange("A69") .setValue("*Terms and conditions apply")
  .setFontSize(14)
  .setHorizontalAlignment("Right");


    invoiceSheet.autoResizeColumns(1, 4);
    invoiceSheet.autoResizeRows(1, invoiceSheet.getLastRow());
    invoiceSheet.setColumnWidth(5, 200);
    invoiceSheet.getRange(1, 1, invoiceSheet.getMaxRows(), invoiceSheet.getMaxColumns()).setBorder(false, false, false, false, false, false);

  
    insertFooterImage(invoiceSheet);

    const fileName = `${student}_${invoiceNumber}.pdf`;
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const url = spreadsheet.getUrl().replace(/edit$/, '');
    const sheetId = invoiceSheet.getSheetId();

    const exportUrl = `${url}export?format=pdf&gid=${sheetId}&size=A4&portrait=true&fitw=true&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false&horizontal_alignment=CENTER&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5`;

    const token = ScriptApp.getOAuthToken();
    const response = UrlFetchApp.fetch(exportUrl, {
      headers: { 'Authorization': 'Bearer ' + token }
    });

    const blob = response.getBlob().setName(fileName);
    folder.createFile(blob);
    ss.deleteSheet(invoiceSheet);
  }

  props.setProperty("lastStudentIndex", endIndex);
  SpreadsheetApp.getUi().alert(`Generated invoices for students ${lastStudentIndex + 1} to ${endIndex}`);
}


function insertLogo(invoiceSheet) {
  const logoUrl = "https://eximuseducation.com/uploads/Black%201-01-01%201.png";
  const imageBlob = UrlFetchApp.fetch(logoUrl).getBlob();
  const logo = invoiceSheet.insertImage(imageBlob, 1, 1);
  logo.setWidth(265);
  logo.setHeight(112);
}

function insertFooterImage(invoiceSheet) {
  const imageUrl = "https://eximuseducation.com/uploads/invoice-footer-banner.png";
  const response = UrlFetchApp.fetch(imageUrl);
  const blob = response.getBlob();
  const img = invoiceSheet.insertImage(blob, 1, 61); // Approx row 70
  img.setWidth(1400);
  img.setHeight(500);
  invoiceSheet.setRowHeight(61, 100);
  
}
function getOrCreateInvoicesFolder() {
  const folders = DriveApp.getFoldersByName("invoices");
  return folders.hasNext() ? folders.next() : DriveApp.createFolder("invoices");
}
function resetInvoiceProgress() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty("lastStudentIndex");
  props.deleteProperty("lastInvoiceNumber");
  SpreadsheetApp.getUi().alert("Invoice generation progress has been reset.");
}

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Get-Invoices')
    .addItem('Generate Invoice Batch', 'generateStyledInvoiceBatch')
    .addItem('Reset Invoice Progress', 'resetInvoiceProgress')
    .addToUi();
}
