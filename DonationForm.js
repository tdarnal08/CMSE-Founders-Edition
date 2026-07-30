
/**
 * =====================================================
 * DONATION FORM MODULE
 * HBC Management System
 * Version 2.3
 * =====================================================
 */


function saveDonationForm() {

  const ui = SpreadsheetApp.getUi();

  const ss = SpreadsheetApp.getActive();


  const form =
    ss.getSheetByName("🟡 Donation Form");

  const donations =
    ss.getSheetByName("🟡 Donations");

  const members =
    ss.getSheetByName("🟢 Members");


  if (!form || !donations) {

    ui.alert("Donation sheet not found.");
    return;

  }


  const memberID =
    form.getRange("B3").getValue();


  if (!memberID) {

    ui.alert("Please enter Member ID.");
    return;

  }


  let memberName = "";


  if (members) {

    const data =
      members.getDataRange().getValues();


    for (let i = 1; i < data.length; i++) {

      if (
        String(data[i][0]).trim() ===
        String(memberID).trim()
      ) {

        memberName =
          data[i][4];

        form.getRange("B4")
          .setValue(memberName);

        break;

      }

    }

  }


  if (!memberName) {

    ui.alert(
      "Member ID not found.\n\nPlease check the Member ID."
    );

    return;

  }


  const donationType =
    form.getRange("B5").getValue();


  const amount =
    form.getRange("B6").getValue();


  const paymentMethod =
    form.getRange("B7").getValue();


  const notes =
    form.getRange("B8").getValue();


  if (
    !donationType ||
    !amount ||
    !paymentMethod
  ) {

    ui.alert(
      "Please complete Donation Type, Amount, and Payment Method."
    );

    return;

  }


  const donationID =
    getNextDonationID();


  const receiptNumber =
    getNextReceiptNumber();


  const confirm = ui.alert(

    "Confirm Donation",

    "Member:\n" +
    memberName +

    "\n\nAmount:\n$" +
    Number(amount).toFixed(2) +

    "\n\nType:\n" +
    donationType +

    "\n\nPayment:\n" +
    paymentMethod +

    "\n\nReceipt:\n" +
    receiptNumber +

    "\n\nSave donation?",

    ui.ButtonSet.YES_NO

  );


  if (
    confirm !== ui.Button.YES
  ) {

    return;

  }


  // =====================================================
  // SAVE DONATION
  // =====================================================

  donations.appendRow([

    donationID,

    new Date(),

    memberID,

    memberName,

    donationType,

    amount,

    paymentMethod,

    receiptNumber,

    Session.getActiveUser().getEmail(),

    new Date(),

    notes

  ]);


  // =====================================================
  // REFRESH MEMBER DONATION SUMMARY
  // =====================================================

  const memberForm =
    ss.getSheetByName("🟢 Member Form");


  if (memberForm) {

    const summary =
      getMemberDonationSummary(memberID);


    memberForm.getRange("B38")
      .setValue(summary.lastDonation);


    memberForm.getRange("D38")
      .setValue(summary.lifetimeGiving);


    memberForm.getRange("G38")
      .setValue(summary.recentDonations);

  }


  // =====================================================
  // CLEAR DONATION ENTRY FORM
  // =====================================================

  form.getRange("B3:B8")
    .clearContent();


  // =====================================================
  // DISPLAY LAST SAVED DONATION INFORMATION
  // =====================================================

  form.getRange("B10")
    .setValue(donationID);


  form.getRange("B11")
    .setValue(receiptNumber);


  form.getRange("B12")
    .setValue(new Date());


  // =====================================================
  // CONFIRMATION
  // =====================================================

  ui.alert(

    "✅ Donation Saved!\n\n" +
    "Receipt: " +
    receiptNumber

  );

}
