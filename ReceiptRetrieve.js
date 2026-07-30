/**
 * =====================================================
 * RECEIPT RETRIEVAL MODULE
 * HBC MANAGEMENT SYSTEM
 * Version 2.0
 * =====================================================
 *
 * SEARCH BY:
 * - Receipt Number
 * - Member ID
 * - Donor Name
 * - Phone Number
 *
 * SHEETS:
 * 🟢 Members
 * 🟡 Donations
 * 🧾 Receipt Template
 *
 * =====================================================
 */


/**
 * =====================================================
 * RETRIEVE RECEIPT
 * =====================================================
 */

function retrieveReceipt() {

  const ui =
    SpreadsheetApp.getUi();

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  const donations =
    ss.getSheetByName(
      "🟡 Donations"
    );


  const members =
    ss.getSheetByName(
      "🟢 Members"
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

      "Donations sheet not found.\n\n" +

      "Please make sure the sheet is named:\n" +

      "🟡 Donations"

    );

    return;

  }


  if (!members) {

    ui.alert(

      "Members sheet not found.\n\n" +

      "Please make sure the sheet is named:\n" +

      "🟢 Members"

    );

    return;

  }


  if (!receipt) {

    ui.alert(

      "Receipt Template not found.\n\n" +

      "Please make sure the sheet is named:\n" +

      "🧾 Receipt Template"

    );

    return;

  }


  // =====================================================
  // ASK FOR SEARCH VALUE
  // =====================================================

  const response =
    ui.prompt(

      "🔎 Retrieve Receipt",

      "Enter Receipt Number, Member ID, Donor Name, or Phone Number:",

      ui.ButtonSet.OK_CANCEL

    );


  if (

    response.getSelectedButton() !==

    ui.Button.OK

  ) {

    return;

  }


  const searchTerm =

    response

      .getResponseText()

      .trim();


  if (!searchTerm) {

    ui.alert(

      "Please enter a search value."

    );

    return;

  }


  // =====================================================
  // SEARCH MEMBERS BY PHONE
  // =====================================================

  const memberData =

    members

      .getDataRange()

      .getValues();


  const searchLower =

    searchTerm.toLowerCase();


  const normalizedSearchPhone =

    normalizePhoneNumber(

      searchTerm

    );


  const matchingMemberIDs = [];


  for (

    let i = 1;

    i < memberData.length;

    i++

  ) {

    const memberRow =

      memberData[i];


    // -----------------------------------------------
    // MEMBERS SHEET COLUMNS
    // -----------------------------------------------
    //
    // A = Member ID
    // E = Full Name
    // I = Phone
    //

    const memberID =

      String(

        memberRow[0] || ""

      ).trim();


    const fullName =

      String(

        memberRow[4] || ""

      ).trim();


    const phone =

      String(

        memberRow[8] || ""

      ).trim();


    // =================================================
    // PHONE MATCH
    // =================================================

    const normalizedMemberPhone =

      normalizePhoneNumber(

        phone

      );


    if (

      normalizedSearchPhone &&

      normalizedMemberPhone &&

      normalizedMemberPhone ===

      normalizedSearchPhone

    ) {

      matchingMemberIDs.push(

        memberID

      );

    }

  }


  // =====================================================
  // GET DONATION DATA
  // =====================================================

  const donationData =

    donations

      .getDataRange()

      .getValues();


  if (

    donationData.length <= 1

  ) {

    ui.alert(

      "No donation records were found."

    );

    return;

  }


  // =====================================================
  // SEARCH DONATIONS
  // =====================================================

  const matches = [];


  for (

    let i = 1;

    i < donationData.length;

    i++

  ) {


    const row =

      donationData[i];


    // =================================================
    // DONATIONS SHEET COLUMNS
    // =================================================
    //
    // A = Donation ID
    // B = Date
    // C = Member ID
    // D = Member Name
    // E = Donation Type
    // F = Amount
    // G = Payment Method
    // H = Receipt Number
    //


    const donationID =

      String(

        row[0] || ""

      ).trim();


    const donationDate =

      row[1];


    const memberID =

      String(

        row[2] || ""

      ).trim();


    const memberName =

      String(

        row[3] || ""

      ).trim();


    const donationType =

      String(

        row[4] || ""

      ).trim();


    const amount =

      row[5];


    const paymentMethod =

      String(

        row[6] || ""

      ).trim();


    const receiptNumber =

      String(

        row[7] || ""

      ).trim();


    // =================================================
    // DIRECT SEARCH
    // =================================================

    const directMatch =

      receiptNumber

        .toLowerCase()

        .includes(

          searchLower

        ) ||

      memberID

        .toLowerCase()

        .includes(

          searchLower

        ) ||

      memberName

        .toLowerCase()

        .includes(

          searchLower

        );


    // =================================================
    // PHONE SEARCH
    // =================================================

    const phoneMatch =

      matchingMemberIDs

        .some(

          function(

            matchedMemberID

          ) {

            return (

              matchedMemberID ===

              memberID

            );

          }

        );


    // =================================================
    // ADD MATCH
    // =================================================

    if (

      directMatch ||

      phoneMatch

    ) {

      matches.push({

        rowIndex:

          i,

        donationID:

          donationID,

        donationDate:

          donationDate,

        memberID:

          memberID,

        memberName:

          memberName,

        donationType:

          donationType,

        amount:

          amount,

        paymentMethod:

          paymentMethod,

        receiptNumber:

          receiptNumber

      });

    }

  }


  // =====================================================
  // NO MATCH
  // =====================================================

  if (

    matches.length === 0

  ) {

    ui.alert(

      "No matching donation was found.\n\n" +

      "Search value:\n" +

      searchTerm

    );

    return;

  }


  // =====================================================
  // ONE MATCH
  // =====================================================

  if (

    matches.length === 1

  ) {

    populateReceiptFromDonation(

      matches[0],

      receipt

    );


    ui.alert(

      "✅ Receipt Retrieved!\n\n" +

      "Receipt:\n" +

      matches[0].receiptNumber +

      "\n\nDonor:\n" +

      matches[0].memberName +

      "\n\nAmount:\n$" +

      Number(

        matches[0].amount

      ).toFixed(2)

    );


    receipt.activate();


    return;

  }


  // =====================================================
  // MULTIPLE MATCHES
  // =====================================================

  showReceiptMatchesDialog(

    matches,

    receipt

  );

}


/**
 * =====================================================
 * POPULATE RECEIPT TEMPLATE
 * =====================================================
 */

function populateReceiptFromDonation(

  donation,

  receipt

) {


  // =====================================================
  // RECEIPT NUMBER
  // =====================================================

  receipt

    .getRange(

      "C6"

    )

    .setValue(

      "Receipt Number: " +

      donation.receiptNumber

    );


  // =====================================================
  // DONOR NAME
  // =====================================================

  receipt

    .getRange(

      "B8"

    )

    .setValue(

      donation.memberName

    );


  // =====================================================
  // DATE
  // =====================================================

  if (

    donation.donationDate

  ) {

    receipt

      .getRange(

        "C8"

      )

      .setValue(

        "Date: " +

        Utilities.formatDate(

          new Date(

            donation.donationDate

          ),

          Session.getScriptTimeZone(),

          "MM/dd/yyyy"

        )

      );

  }


  // =====================================================
  // CONTRIBUTION AMOUNT
  // =====================================================

  receipt

    .getRange(

      "B9"

    )

    .setValue(

      donation.amount

    );


  // =====================================================
  // DONATION PURPOSE
  // =====================================================

  receipt

    .getRange(

      "B10"

    )

    .setValue(

      donation.donationType

    );


  // =====================================================
  // PAYMENT METHOD
  // =====================================================

  receipt

    .getRange(

      "B11"

    )

    .setValue(

      donation.paymentMethod

    );

}


/**
 * =====================================================
 * MULTIPLE MATCHES DIALOG
 * =====================================================
 */

function showReceiptMatchesDialog(

  matches,

  receipt

) {


  let html =

    '<html>' +

    '<head>' +

    '<style>' +

    'body {' +

    'font-family: Arial, sans-serif;' +

    'padding: 15px;' +

    '}' +

    'table {' +

    'border-collapse: collapse;' +

    'width: 100%;' +

    '}' +

    'th, td {' +

    'border: 1px solid #ccc;' +

    'padding: 8px;' +

    'text-align: left;' +

    '}' +

    'th {' +

    'background: #f2f2f2;' +

    '}' +

    'button {' +

    'padding: 6px 12px;' +

    'cursor: pointer;' +

    '}' +

    '</style>' +

    '</head>' +

    '<body>' +

    '<h2>🔎 Select Donation</h2>' +

    '<p>Multiple donations were found.</p>' +

    '<table>' +

    '<tr>' +

    '<th>Date</th>' +

    '<th>Donor</th>' +

    '<th>Type</th>' +

    '<th>Amount</th>' +

    '<th>Receipt</th>' +

    '<th></th>' +

    '</tr>';


  matches.forEach(

    function(

      donation,

      index

    ) {


      let displayDate = "";


      if (

        donation.donationDate

      ) {

        displayDate =

          Utilities.formatDate(

            new Date(

              donation.donationDate

            ),

            Session.getScriptTimeZone(),

            "MM/dd/yyyy"

          );

      }


      html +=

        '<tr>' +

        '<td>' +

        escapeHtml(

          displayDate

        ) +

        '</td>' +

        '<td>' +

        escapeHtml(

          donation.memberName

        ) +

        '</td>' +

        '<td>' +

        escapeHtml(

          donation.donationType

        ) +

        '</td>' +

        '<td>$' +

        Number(

          donation.amount

        ).toFixed(2) +

        '</td>' +

        '<td>' +

        escapeHtml(

          donation.receiptNumber

        ) +

        '</td>' +

        '<td>' +

        '<button onclick="selectDonation(' +

        index +

        ')">' +

        'Select' +

        '</button>' +

        '</td>' +

        '</tr>';

    }

  );


  html +=

    '</table>' +


    '<script>' +


    'const donations = ' +

    JSON.stringify(

      matches

    ) +

    ';' +


    'function selectDonation(index) {' +


    'google.script.run' +

    '.withSuccessHandler(function() {' +


    'google.script.host.close();' +


    '})' +


    '.loadSelectedReceipt(' +


    'donations[index]' +


    ');' +


    '}' +


    '</script>' +


    '</body>' +

    '</html>';


  const dialog =

    HtmlService

      .createHtmlOutput(

        html

      )

      .setWidth(

        800

      )

      .setHeight(

        500

      );


  SpreadsheetApp

    .getUi()

    .showModalDialog(

      dialog,

      "🔎 Select Receipt"

    );

}


/**
 * =====================================================
 * LOAD SELECTED RECEIPT
 * =====================================================
 */

function loadSelectedReceipt(

  donation

) {


  const ss =

    SpreadsheetApp

      .getActiveSpreadsheet();


  const receipt =

    ss.getSheetByName(

      "🧾 Receipt Template"

    );


  if (!receipt) {

    throw new Error(

      "Receipt Template not found."

    );

  }


  populateReceiptFromDonation(

    donation,

    receipt

  );


  receipt.activate();

}


/**
 * =====================================================
 * NORMALIZE PHONE NUMBER
 * =====================================================
 *
 * Removes:
 * - Spaces
 * - Dashes
 * - Parentheses
 * - Dots
 * - Plus signs
 *
 * Example:
 *
 * (614) 555-1234
 *
 * becomes:
 *
 * 6145551234
 *
 * =====================================================
 */

function normalizePhoneNumber(

  phone

) {

  return String(

    phone || ""

  )

    .replace(

      /\D/g,

      ""

    );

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