/**
 * =====================================================
 * DONATION ENTRY MODULE
 * HBC Management System
 * Version 2.2 - Foundation
 * =====================================================
 */


function recordDonation() {

  const ui = SpreadsheetApp.getUi();

  const ss = SpreadsheetApp.getActive();


  const donations = ss.getSheetByName("🟡 Donations");


  if (!donations) {

    ui.alert("Donation sheet not found.");
    return;

  }


  // Member ID

  const memberResponse = ui.prompt(
    "💰 Record Donation",
    "Enter Member ID:",
    ui.ButtonSet.OK_CANCEL
  );


  if (memberResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }


  const memberID = memberResponse.getResponseText()
    .trim();



  // Donation Amount

  const amountResponse = ui.prompt(
    "Donation Amount",
    "Enter donation amount:",
    ui.ButtonSet.OK_CANCEL
  );


  if (amountResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }


  const amount = Number(
    amountResponse.getResponseText()
  );


  if (isNaN(amount)) {

    ui.alert("Invalid amount.");
    return;

  }



  // Donation Type

  const typeResponse = ui.prompt(
    "Donation Type",
    "Enter type:\n\nGeneral Donation\nBuilding Fund\nFestival Fund\nEducation Fund\nCommunity Service",
    ui.ButtonSet.OK_CANCEL
  );


  if (typeResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }


  const donationType =
    typeResponse.getResponseText()
    .trim();



  // Payment Method

  const paymentResponse = ui.prompt(
    "Payment Method",
    "Enter payment method:\n\nCash\nCheck\nCard\nOnline",
    ui.ButtonSet.OK_CANCEL
  );


  if (paymentResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }


  const paymentMethod =
    paymentResponse.getResponseText()
    .trim();



  // Generate IDs

  const donationID =
    getNextDonationID();


  const receiptNumber =
    getNextReceiptNumber();



  const confirm = ui.alert(

    "Confirm Donation",

    "Member ID:\n" + memberID +
    "\n\nAmount:\n$" + amount.toFixed(2) +
    "\n\nType:\n" + donationType +
    "\n\nPayment:\n" + paymentMethod +
    "\n\nReceipt:\n" + receiptNumber +
    "\n\nSave donation?",

    ui.ButtonSet.YES_NO

  );


  if (confirm !== ui.Button.YES) {

    return;

  }



  donations.appendRow([

    donationID,

    new Date(),

    memberID,

    "",

    donationType,

    amount,

    paymentMethod,

    receiptNumber,

    Session.getActiveUser().getEmail(),

    new Date(),

    ""

  ]);



  ui.alert(

    "✅ Donation Recorded Successfully!\n\n" +
    "Receipt: " + receiptNumber

  );


}