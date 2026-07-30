/**
 * =====================================================
 * RECEIPT GENERATOR MODULE
 * HBC MANAGEMENT SYSTEM
 * Version 3.2
 * =====================================================
 *
 * Features:
 *
 * • Search donation by Member ID
 * • Search donation by donor name
 * • Search donation by Receipt Number
 * • Search donation by Donation ID
 * • Select from multiple matching donations
 * • Populate receipt template
 * • Read organization information from Settings
 * • Read EIN from Settings
 * • Read receipt messages from Settings
 * • Read logo IDs from Settings
 * • Insert Google Drive logos
 * • Format amount as currency
 * • Format receipt date
 *
 * =====================================================
 */


/**
 * =====================================================
 * GENERATE RECEIPT
 * =====================================================
 */

function generateReceipt() {

  const ui =
    SpreadsheetApp.getUi();

  const ss =
    SpreadsheetApp.getActive();


  const donations =
    ss.getSheetByName(
      "🟡 Donations"
    );


  const receipt =
    ss.getSheetByName(
      "🧾 Receipt Template"
    );


  // =====================================================
  // CHECK REQUIRED SHEETS
  // =====================================================

  if (!donations) {

    ui.alert(
      "Donation database not found.\n\n" +
      "Required sheet:\n" +
      "🟡 Donations"
    );

    return;

  }


  if (!receipt) {

    ui.alert(
      "Receipt Template not found.\n\n" +
      "Required sheet:\n" +
      "🧾 Receipt Template"
    );

    return;

  }


  // =====================================================
  // SEARCH PROMPT
  // =====================================================

  const response =
    ui.prompt(

      "🧾 Generate Donation Receipt",

      "Search by:\n\n" +

      "• Member ID\n" +
      "• Donor Name\n" +
      "• Receipt Number\n" +
      "• Donation ID\n\n" +

      "Enter your search value:",

      ui.ButtonSet.OK_CANCEL

    );


  if (
    response.getSelectedButton() !==
    ui.Button.OK
  ) {

    return;

  }


  const searchValue =
    response
      .getResponseText()
      .toString()
      .trim();


  if (!searchValue) {

    ui.alert(
      "Please enter a search value."
    );

    return;

  }


  // =====================================================
  // FIND DONATIONS
  // =====================================================

  const matches =
    findDonationMatches(
      searchValue,
      donations
    );


  if (
    matches.length === 0
  ) {

    ui.alert(

      "No donation records found.\n\n" +

      "Search value:\n" +

      searchValue

    );

    return;

  }


  // =====================================================
  // SELECT DONATION
  // =====================================================

  const selectedDonation =
    selectDonationMatch(
      matches
    );


  if (!selectedDonation) {

    return;

  }


  // =====================================================
  // POPULATE RECEIPT
  // =====================================================

  populateReceiptTemplate(

    selectedDonation,

    receipt

  );


  // =====================================================
  // SHOW RECEIPT
  // =====================================================

  receipt.activate();


  ui.alert(

    "✅ Receipt Generated!\n\n" +

    "Receipt Number:\n" +

    selectedDonation.receiptNumber +

    "\n\nDonor:\n" +

    selectedDonation.memberName +

    "\n\nAmount:\n$" +

    selectedDonation.amount
      .toFixed(2) +

    "\n\nThe receipt is ready to review."

  );

}


/**
 * =====================================================
 * FIND DONATION MATCHES
 * =====================================================
 */

function findDonationMatches(
  searchValue,
  donations
) {

  const data =
    donations
      .getDataRange()
      .getValues();


  const search =
    String(searchValue)
      .trim()
      .toLowerCase();


  const matches = [];


  for (
    let i = 1;
    i < data.length;
    i++
  ) {

    const row =
      data[i];


    /*
     * Donations database columns:
     *
     * 0  Donation ID
     * 1  Date
     * 2  Member ID
     * 3  Member Name
     * 4  Donation Type
     * 5  Amount
     * 6  Payment Method
     * 7  Receipt Number
     * 8  Created By
     * 9  Created Date
     * 10 Notes
     */


    const donationID =
      String(
        row[0] || ""
      )
      .trim()
      .toLowerCase();


    const memberID =
      String(
        row[2] || ""
      )
      .trim()
      .toLowerCase();


    const memberName =
      String(
        row[3] || ""
      )
      .trim()
      .toLowerCase();


    const receiptNumber =
      String(
        row[7] || ""
      )
      .trim()
      .toLowerCase();


    if (

      donationID.includes(
        search
      ) ||

      memberID.includes(
        search
      ) ||

      memberName.includes(
        search
      ) ||

      receiptNumber.includes(
        search
      )

    ) {

      matches.push({

        rowNumber:
          i + 1,

        donationID:
          row[0],

        date:
          row[1],

        memberID:
          row[2],

        memberName:
          row[3],

        donationType:
          row[4],

        amount:
          Number(
            row[5]
          ) || 0,

        paymentMethod:
          row[6],

        receiptNumber:
          row[7],

        createdBy:
          row[8],

        createdDate:
          row[9],

        notes:
          row[10]

      });

    }

  }


  return matches;

}


/**
 * =====================================================
 * SELECT DONATION MATCH
 * =====================================================
 */

function selectDonationMatch(
  matches
) {

  const ui =
    SpreadsheetApp.getUi();


  // =====================================================
  // ONE MATCH
  // =====================================================

  if (
    matches.length === 1
  ) {

    return matches[0];

  }


  // =====================================================
  // MULTIPLE MATCHES
  // =====================================================

  let message =
    "Multiple donation records found.\n\n";


  for (
    let i = 0;
    i < matches.length;
    i++
  ) {

    const item =
      matches[i];


    message +=

      (i + 1) +

      ". " +

      formatReceiptDate(
        item.date
      ) +

      " | " +

      item.memberName +

      " | $" +

      item.amount
        .toFixed(2) +

      " | " +

      item.donationType +

      " | Receipt: " +

      item.receiptNumber +

      "\n\n";

  }


  message +=
    "Enter the number of the donation you want to use.";


  const response =
    ui.prompt(

      "Select Donation",

      message,

      ui.ButtonSet.OK_CANCEL

    );


  if (
    response.getSelectedButton() !==
    ui.Button.OK
  ) {

    return null;

  }


  const selection =
    parseInt(

      response
        .getResponseText()
        .trim(),

      10

    );


  if (

    isNaN(
      selection
    ) ||

    selection < 1 ||

    selection > matches.length

  ) {

    ui.alert(
      "Invalid selection."
    );

    return null;

  }


  return matches[
    selection - 1
  ];

}


/**
 * =====================================================
 * POPULATE RECEIPT TEMPLATE
 * =====================================================
 */

function populateReceiptTemplate(
  donation,
  receipt
) {

  // =====================================================
  // GET SETTINGS
  // =====================================================

  const settings =
    getReceiptSettingsDirect();


  // =====================================================
  // ORGANIZATION INFORMATION
  // =====================================================

  receipt
    .getRange("B1")
    .setValue(
      settings.organizationName
    );


  receipt
    .getRange("B2")
    .setValue(
      settings.organizationAddress
    );


  receipt
    .getRange("B3")
    .setValue(
      settings.phoneEmail
    );


  receipt
    .getRange("B4")
    .setValue(

      settings.taxStatus +

      " EIN " +

      settings.ein

    );


  // =====================================================
  // RECEIPT TITLE
  // =====================================================

  receipt
    .getRange("B6")
    .setValue(
      "CHARITABLE CONTRIBUTION RECEIPT"
    );


  // =====================================================
  // RECEIPT NUMBER
  // =====================================================

  receipt
    .getRange("C6")
    .setValue(

      "Receipt Number: " +

      donation.receiptNumber

    );


  // =====================================================
  // DONOR NAME
  // =====================================================

  receipt
    .getRange("B8")
    .setValue(
      donation.memberName
    );


  // =====================================================
  // DATE
  // =====================================================

  receipt
    .getRange("C8")
    .setValue(

      "Date: " +

      formatReceiptDate(
        donation.date
      )

    );


  // =====================================================
  // CONTRIBUTION AMOUNT
  // =====================================================

  receipt
    .getRange("B9")
    .setValue(
      donation.amount
    )
    .setNumberFormat(
      '$#,##0.00'
    );


  // =====================================================
  // DONATION PURPOSE
  // =====================================================

  receipt
    .getRange("B10")
    .setValue(
      donation.donationType
    );


  // =====================================================
  // PAYMENT METHOD
  // =====================================================

  receipt
    .getRange("B11")
    .setValue(
      donation.paymentMethod
    );


  // =====================================================
  // THANK YOU MESSAGE
  // =====================================================

  receipt
    .getRange("A13")
    .setValue(
      settings.receiptThankYou
    );


  // =====================================================
  // DISCLAIMER
  // =====================================================

  receipt
    .getRange("A15")
    .setValue(
      settings.receiptDisclaimer
    );


  // =====================================================
  // LEFT LOGO
  // =====================================================

  insertReceiptLogo(

    receipt,

    settings.leftLogo,

    "A1"

  );


  // =====================================================
  // RIGHT LOGO
  // =====================================================

  insertReceiptLogo(

    receipt,

    settings.rightLogo,

    "C1"

  );

}


/**
 * =====================================================
 * READ RECEIPT SETTINGS
 * =====================================================
 *
 * Reads columns A and B
 * from ⚙️ Settings.
 *
 * =====================================================
 */

function getReceiptSettingsDirect() {

  const ss =
    SpreadsheetApp.getActive();


  const sheet =
    ss.getSheetByName(
      "⚙️ Settings"
    );


  if (!sheet) {

    throw new Error(

      "The sheet named " +
      "⚙️ Settings " +
      "was not found."

    );

  }


  const lastRow =
    sheet.getLastRow();


  if (
    lastRow < 1
  ) {

    throw new Error(

      "The ⚙️ Settings sheet " +
      "is empty."

    );

  }


  const data =
    sheet
      .getRange(
        1,
        1,
        lastRow,
        2
      )
      .getValues();


  const settings = {};


  for (
    let i = 0;
    i < data.length;
    i++
  ) {

    const key =
      String(
        data[i][0] || ""
      )
      .trim();


    const value =
      data[i][1];


    // Skip blank rows

    if (!key) {

      continue;

    }


    // Skip "Setting" header rows

    if (

      key.toLowerCase() ===
      "setting"

    ) {

      continue;

    }


    // Convert setting name to key

    const normalizedKey =
      key
        .toLowerCase()
        .replace(
          /[^a-z0-9]+/g,
          "_"
        )
        .replace(
          /^_+|_+$/g,
          ""
        );


    settings[
      normalizedKey
    ] = value;

  }


  return {

    organizationName:
      settings.organization_name ||
      "",

    organizationAddress:
      settings.organization_address ||
      "",

    phoneEmail:
      settings.phone_email ||
      "",

    taxStatus:
      settings.tax_status ||
      "",

    ein:
      settings.ein ||
      "",

    leftLogo:
      settings.left_logo ||
      "",

    rightLogo:
      settings.right_logo ||
      "",

    receiptThankYou:
      settings.receipt_thank_you_message ||
      "",

    receiptDisclaimer:
      settings.receipt_disclaimer ||
      ""

  };

}


/**
 * =====================================================
 * INSERT RECEIPT LOGO
 * =====================================================
 *
 * Reads the Google Drive File ID
 * from the Settings sheet.
 *
 * =====================================================
 */

function insertReceiptLogo(
  sheet,
  fileId,
  anchorCell
) {

  if (!fileId) {

    Logger.log(

      "No logo file ID provided for " +
      anchorCell

    );

    return;

  }


  const cleanFileId =
    String(
      fileId
    )
    .trim();


  if (

    !cleanFileId ||

    cleanFileId ===
    "Google Drive File ID"

  ) {

    Logger.log(

      "Invalid logo ID for " +
      anchorCell

    );

    return;

  }


  try {

    // ===================================================
    // GET TARGET CELL
    // ===================================================

    const targetCell =
      sheet.getRange(
        anchorCell
      );


    const targetRow =
      targetCell.getRow();


    const targetColumn =
      targetCell.getColumn();


    // ===================================================
    // REMOVE OLD IMAGE AT ANCHOR
    // ===================================================

    const images =
      sheet.getImages();


    images.forEach(

      function(image) {

        try {

          const position =
            image.getAnchorCell();


          if (

            position.getRow() ===
            targetRow &&

            position.getColumn() ===
            targetColumn

          ) {

            image.remove();

          }

        } catch (error) {

          Logger.log(

            "Could not inspect existing image: " +

            error.message

          );

        }

      }

    );


    // ===================================================
    // GET DRIVE FILE
    // ===================================================

    const file =
      DriveApp.getFileById(
        cleanFileId
      );


    const blob =
      file.getBlob();


    // ===================================================
    // INSERT IMAGE
    // ===================================================

    const image =
      sheet.insertImage(

        blob,

        targetColumn,

        targetRow

      );


    // ===================================================
    // SET SIZE
    // =====================================================

    image.setWidth(
      80
    );


    image.setHeight(
      80
    );


    // ===================================================
    // SET ANCHOR
    // ===================================================

    image.setAnchorCell(
      targetCell
    );


    Logger.log(

      "Logo inserted successfully: " +

      anchorCell

    );


  } catch (error) {

    Logger.log(

      "Could not insert logo at " +

      anchorCell +

      ": " +

      error.message

    );

  }

}


/**
 * =====================================================
 * FORMAT RECEIPT DATE
 * =====================================================
 */

function formatReceiptDate(
  dateValue
) {

  if (

    dateValue instanceof Date

  ) {

    return Utilities.formatDate(

      dateValue,

      Session.getScriptTimeZone(),

      "MM/dd/yyyy"

    );

  }


  return String(
    dateValue
  );

}