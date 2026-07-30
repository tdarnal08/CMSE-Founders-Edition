/**
 * =====================================================
 * MEMBER UPDATE MODULE
 * HBC Management System
 * Version 2.1
 * =====================================================
 */


function updateMember() {

  const ui = SpreadsheetApp.getUi();

  const response = ui.prompt(
    "✏️ Update Member",
    "Enter Member ID:",
    ui.ButtonSet.OK_CANCEL
  );


  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }


  const memberID = response.getResponseText()
    .toString()
    .trim();


  const ss = SpreadsheetApp.getActive();

  const members = ss.getSheetByName("🟢 Members");
  const form = ss.getSheetByName("🟢 Member Form");
  const activity = ss.getSheetByName("🔴 Activity Log");


  if (!members || !form) {

    ui.alert("Required sheet not found.");
    return;

  }


  const data = members.getDataRange().getValues();


  for (let i = 1; i < data.length; i++) {


    if (String(data[i][0]) === memberID) {


      const rowNumber = i + 1;


      // Load member data into form

      form.getRange("B12").setValue(data[i][0]);
      form.getRange("E12").setValue(data[i][1]);

      form.getRange("B14").setValue(data[i][2]);
      form.getRange("E14").setValue(data[i][3]);
      form.getRange("H14").setValue(data[i][4]);

      form.getRange("B16").setValue(data[i][5]);
      form.getRange("E16").setValue(data[i][6]);
      form.getRange("H16").setValue(data[i][7]);

      form.getRange("B18").setValue(data[i][8]);
      form.getRange("E18").setValue(data[i][9]);

      form.getRange("B20").setValue(data[i][10]);

      form.getRange("B22").setValue(data[i][11]);
      form.getRange("E22").setValue(data[i][12]);
      form.getRange("H22").setValue(data[i][13]);

      form.getRange("B24").setValue(data[i][14]);
      form.getRange("E24").setValue(data[i][15]);

      form.getRange("H24").setValue(data[i][16]);

      form.getRange("B26").setValue(data[i][17]);
      form.getRange("E26").setValue(data[i][18]);

      form.getRange("B31").setValue(data[i][19]);
      form.getRange("E31").setValue(data[i][20]);
      form.getRange("G31").setValue(data[i][21]);

      form.getRange("B33").setValue(data[i][22]);

// =====================================================
// LOAD DONATION SUMMARY
// =====================================================

const summary = getMemberDonationSummary(memberID);

form.getRange("B38")
  .setValue(summary.lastDonation);

form.getRange("D38")
  .setValue(summary.lifetimeGiving);

form.getRange("G38")
  .setValue(summary.recentDonations);

      // Ask confirmation

      const confirm = ui.alert(
        "Member Loaded",
        "Member information loaded into the form.\n\nMake your changes, then use Save Changes.",
        ui.ButtonSet.OK
      );


      return;

    }

  }


  ui.alert(
    "No member found:\n\n" + memberID
  );

}