/**
 * =====================================================
 * RECEIPT PDF MODULE
 * HBC MANAGEMENT SYSTEM
 * Version 2.0
 * =====================================================
 *
 * FUNCTIONS:
 *
 * saveReceiptAsPDF()
 *   Saves the current receipt as a PDF.
 *
 * printReceipt()
 *   Opens the current receipt PDF for printing.
 *   If the PDF does not exist yet, it creates it first.
 *
 * getOrCreateReceiptFolder()
 *   Finds or creates the HBC Donation Receipts folder.
 *
 * exportReceiptSheetAsPDF()
 *   Exports the receipt template as a PDF.
 *
 * =====================================================
 */


/**
 * =====================================================
 * SAVE RECEIPT AS PDF
 * =====================================================
 */

function saveReceiptAsPDF() {

  const ui =
    SpreadsheetApp.getUi();

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const receipt =
    ss.getSheetByName(
      "🧾 Receipt Template"
    );


  if (!receipt) {

    ui.alert(
      "Receipt Template not found.\n\n" +
      "Please make sure the sheet is named:\n" +
      "🧾 Receipt Template"
    );

    return;

  }


  // =====================================================
  // GET RECEIPT INFORMATION
  // =====================================================

  const receiptNumber =
    getReceiptNumberFromTemplate(
      receipt
    );

  const donorName =
    getDonorNameFromTemplate(
      receipt
    );

  const receiptDate =
    getReceiptDateFromTemplate(
      receipt
    );


  // =====================================================
  // VALIDATE RECEIPT
  // =====================================================

  if (!receiptNumber) {

    ui.alert(

      "No receipt has been generated yet.\n\n" +

      "Please generate a receipt first."

    );

    return;

  }


  // =====================================================
  // CONFIRM SAVE
  // =====================================================

  const confirm =
    ui.alert(

      "Save Receipt as PDF",

      "Receipt Number:\n" +
      receiptNumber +

      "\n\nDonor:\n" +
      donorName +

      "\n\nDate:\n" +
      receiptDate +

      "\n\nSave this receipt as a PDF?",

      ui.ButtonSet.YES_NO

    );


  if (
    confirm !==
    ui.Button.YES
  ) {

    return;

  }


  try {

    // ===================================================
    // GET OR CREATE RECEIPT FOLDER
    // ===================================================

    const folder =
      getOrCreateReceiptFolder();


    // ===================================================
    // CREATE FILE NAME
    // ===================================================

    const fileName =
      buildReceiptFileName(

        receiptNumber,

        donorName,

        receiptDate

      );


    // ===================================================
    // CHECK FOR EXISTING PDF
    // ===================================================

    const existingFiles =
      folder.getFilesByName(
        fileName
      );


    if (
      existingFiles.hasNext()
    ) {

      ui.alert(

        "⚠️ Receipt PDF Already Exists\n\n" +

        fileName +

        "\n\nThe existing PDF was not duplicated."

      );

      return;

    }


    // ===================================================
    // CREATE PDF
    // ===================================================

    const pdfBlob =
      exportReceiptSheetAsPDF(

        ss,

        receipt

      );


    pdfBlob.setName(
      fileName
    );


    // ===================================================
    // SAVE PDF
    // =====================================================

    const pdfFile =
      folder.createFile(
        pdfBlob
      );


    // ===================================================
    // SUCCESS MESSAGE
    // =====================================================

    ui.alert(

      "✅ Receipt PDF Saved!\n\n" +

      "Receipt:\n" +
      receiptNumber +

      "\n\nFile Name:\n" +
      fileName +

      "\n\nFolder:\n" +
      folder.getName() +

      "\n\nThe PDF has been saved successfully."

    );


    Logger.log(

      "Receipt PDF saved:\n" +

      pdfFile.getUrl()

    );


  } catch (error) {

    ui.alert(

      "❌ Could not save receipt PDF.\n\n" +

      error.message

    );


    Logger.log(

      "Receipt PDF Error:\n" +

      error.stack

    );

  }

}


/**
 * =====================================================
 * PRINT RECEIPT
 * =====================================================
 *
 * This function:
 *
 * 1. Checks that a receipt exists.
 * 2. Looks for an existing PDF.
 * 3. Creates the PDF if one does not exist.
 * 4. Opens the saved PDF.
 *
 * =====================================================
 */

function printReceipt() {

  const ui =
    SpreadsheetApp.getUi();

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const receipt =
    ss.getSheetByName(
      "🧾 Receipt Template"
    );


  if (!receipt) {

    ui.alert(

      "Receipt Template not found."

    );

    return;

  }


  // =====================================================
  // GET RECEIPT INFORMATION
  // =====================================================

  const receiptNumber =
    getReceiptNumberFromTemplate(
      receipt
    );

  const donorName =
    getDonorNameFromTemplate(
      receipt
    );

  const receiptDate =
    getReceiptDateFromTemplate(
      receipt
    );


  // =====================================================
  // VALIDATE
  // =====================================================

  if (!receiptNumber) {

    ui.alert(

      "No receipt has been generated yet.\n\n" +

      "Please generate a receipt first."

    );

    return;

  }


  try {

    // ===================================================
    // GET RECEIPT FOLDER
    // ===================================================

    const folder =
      getOrCreateReceiptFolder();


    // ===================================================
    // BUILD FILE NAME
    // ===================================================

    const fileName =
      buildReceiptFileName(

        receiptNumber,

        donorName,

        receiptDate

      );


    // ===================================================
    // FIND EXISTING PDF
    // ===================================================

    const existingFiles =
      folder.getFilesByName(
        fileName
      );


    let pdfFile;


    if (
      existingFiles.hasNext()
    ) {

      // ================================================
      // USE EXISTING PDF
      // ================================================

      pdfFile =
        existingFiles.next();


    } else {

      // ================================================
      // CREATE NEW PDF
      // ================================================

      const pdfBlob =
        exportReceiptSheetAsPDF(

          ss,

          receipt

        );


      pdfBlob.setName(
        fileName
      );


      pdfFile =
        folder.createFile(
          pdfBlob
        );

    }


    // ===================================================
    // GET FILE URL
    // ===================================================

    const fileUrl =
      pdfFile.getUrl();


    // ===================================================
    // CREATE PRINT DIALOG
    // ===================================================

    const html =

      '<html>' +

      '<head>' +

      '<base target="_blank">' +

      '<style>' +

      'body {' +
      'font-family: Arial, sans-serif;' +
      'text-align: center;' +
      'padding: 30px;' +
      '}' +

      'h2 {' +
      'margin-bottom: 10px;' +
      '}' +

      'p {' +
      'font-size: 14px;' +
      '}' +

      'button {' +
      'font-size: 16px;' +
      'padding: 12px 24px;' +
      'cursor: pointer;' +
      '}' +

      '</style>' +

      '</head>' +

      '<body>' +

      '<h2>🖨️ Receipt Ready to Print</h2>' +

      '<p><strong>Receipt:</strong> ' +

      escapeHtml(
        receiptNumber
      ) +

      '</p>' +

      '<p><strong>Donor:</strong> ' +

      escapeHtml(
        donorName
      ) +

      '</p>' +

      '<p>The receipt PDF is ready.</p>' +

      '<br>' +

      '<button onclick="openAndClose()">' +

      '🖨️ Open Receipt for Printing' +

      '</button>' +

      '<script>' +

      'function openAndClose() {' +

      'window.open(' +

      JSON.stringify(
        fileUrl
      ) +

      ', "_blank");' +

      'google.script.host.close();' +

      '}' +

      '</script>' +

      '</body>' +

      '</html>';


    const dialog =
      HtmlService

        .createHtmlOutput(
          html
        )

        .setWidth(450)

        .setHeight(280);


    ui.showModalDialog(

      dialog,

      "Print Receipt"

    );


  } catch (error) {

    ui.alert(

      "❌ Could not prepare receipt for printing.\n\n" +

      error.message

    );


    Logger.log(

      "Print Receipt Error:\n" +

      error.stack

    );

  }

}


/**
 * =====================================================
 * GET OR CREATE RECEIPT FOLDER
 * =====================================================
 */

function getOrCreateReceiptFolder() {

  const folderName =
    "HBC Donation Receipts";


  const folders =
    DriveApp.getFoldersByName(

      folderName

    );


  if (
    folders.hasNext()
  ) {

    return folders.next();

  }


  return DriveApp.createFolder(

    folderName

  );

}


/**
 * =====================================================
 * EXPORT RECEIPT SHEET AS PDF
 * =====================================================
 */

function exportReceiptSheetAsPDF(

  ss,

  sheet

) {

  const spreadsheetId =
    ss.getId();


  const sheetId =
    sheet.getSheetId();


  const url =

    "https://docs.google.com/spreadsheets/d/" +

    spreadsheetId +

    "/export?" +

    "format=pdf" +

    "&gid=" +
    sheetId +

    "&size=LETTER" +

    "&portrait=true" +

    "&fitw=true" +

    "&sheetnames=false" +

    "&printtitle=false" +

    "&pagenumbers=false" +

    "&gridlines=false" +

    "&fzr=false" +

    "&top_margin=0.25" +

    "&bottom_margin=0.25" +

    "&left_margin=0.25" +

    "&right_margin=0.25";


  const token =
    ScriptApp.getOAuthToken();


  const response =
    UrlFetchApp.fetch(

      url,

      {

        headers: {

          Authorization:

            "Bearer " +

            token

        },

        muteHttpExceptions:

          true

      }

    );


  const responseCode =
    response.getResponseCode();


  if (
    responseCode !==
    200
  ) {

    throw new Error(

      "PDF export failed.\n\n" +

      "Response code: " +

      responseCode

    );

  }


  return response

    .getBlob()

    .setContentType(

      "application/pdf"

    );

}


/**
 * =====================================================
 * BUILD RECEIPT PDF FILE NAME
 * =====================================================
 */

function buildReceiptFileName(

  receiptNumber,

  donorName,

  receiptDate

) {

  const safeReceiptNumber =
    sanitizeFileName(

      receiptNumber

    );


  const safeDonorName =
    sanitizeFileName(

      donorName ||

      "Unknown Donor"

    );


  const safeDate =
    sanitizeFileName(

      receiptDate ||

      Utilities.formatDate(

        new Date(),

        Session.getScriptTimeZone(),

        "MM-dd-yyyy"

      )

    );


  return (

    safeReceiptNumber +

    " - " +

    safeDonorName +

    " - " +

    safeDate +

    ".pdf"

  );

}


/**
 * =====================================================
 * GET RECEIPT NUMBER
 * =====================================================
 *
 * Current receipt layout:
 *
 * C6 = Receipt Number
 *
 * =====================================================
 */

function getReceiptNumberFromTemplate(

  sheet

) {

  const value =

    sheet

      .getRange(

        "C6"

      )

      .getDisplayValue();


  return value

    .replace(

      "Receipt Number:",

      ""

    )

    .trim();

}


/**
 * =====================================================
 * GET DONOR NAME
 * =====================================================
 *
 * Current receipt layout:
 *
 * B8 = Donor Name
 *
 * =====================================================
 */

function getDonorNameFromTemplate(

  sheet

) {

  return sheet

    .getRange(

      "B8"

    )

    .getDisplayValue()

    .trim();

}


/**
 * =====================================================
 * GET RECEIPT DATE
 * =====================================================
 *
 * Current receipt layout:
 *
 * C8 = Date
 *
 * =====================================================
 */

function getReceiptDateFromTemplate(

  sheet

) {

  const value =

    sheet

      .getRange(

        "C8"

      )

      .getDisplayValue();


  return value

    .replace(

      "Date:",

      ""

    )

    .trim();

}


/**
 * =====================================================
 * SANITIZE FILE NAME
 * =====================================================
 */

function sanitizeFileName(

  value

) {

  return String(

    value || ""

  )

    .replace(

      /[\\\/:*?"<>|#%]/g,

      "-"

    )

    .replace(

      /\s+/g,

      " "

    )

    .trim();

}


/**
 * =====================================================
 * ESCAPE HTML
 * =====================================================
 */

function escapeHtml(

  value

) {

  return String(

    value || ""

  )

    .replace(

      /&/g,

      "&amp;"

    )

    .replace(

      /</g,

      "&lt;"

    )

    .replace(

      />/g,

      "&gt;"

    )

    .replace(

      /"/g,

      "&quot;"

    )

    .replace(

      /'/g,

      "&#039;"

    );

}