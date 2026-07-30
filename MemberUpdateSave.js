/**
 * =====================================================
 * SAVE MEMBER CHANGES MODULE
 * HBC Management System
 * Version 2.1 - Corrected Database Mapping
 * =====================================================
 */


function saveMemberChanges() {

  const ui = SpreadsheetApp.getUi();

  const ss = SpreadsheetApp.getActive();

  const form = ss.getSheetByName("🟢 Member Form");
  const members = ss.getSheetByName("🟢 Members");
  const activity = ss.getSheetByName("🔴 Activity Log");


  if (!form || !members) {
    ui.alert("Required sheet not found.");
    return;
  }


  const memberID = form.getRange("B12").getValue();


  if (!memberID) {
    ui.alert("No member loaded.");
    return;
  }


  const confirm = ui.alert(
    "Confirm Update",
    "Update member:\n\n" + memberID + "\n\nContinue?",
    ui.ButtonSet.YES_NO
  );


  if (confirm !== ui.Button.YES) {
    return;
  }


  const data = members.getDataRange().getValues();


  for (let i = 1; i < data.length; i++) {


    if (String(data[i][0]) === String(memberID)) {


      const rowNumber = i + 1;


      // Preserve original Created Date
      const createdDate = data[i][23];


      const updatedRow = [

        data[i][0], // Original Member ID
        data[i][1], // Original Family ID

        form.getRange("B14").getValue(), // First Name
        form.getRange("E14").getValue(), // Last Name
        form.getRange("H14").getValue(), // Full Name

        form.getRange("B16").getValue(), // Gender
        form.getRange("E16").getValue(), // DOB
        form.getRange("H16").getValue(), // Age

        form.getRange("B18").getValue(), // Phone
        form.getRange("E18").getValue(), // Email

        form.getRange("B20").getValue(), // Address

        form.getRange("B22").getValue(), // City
        form.getRange("E22").getValue(), // State
        form.getRange("H22").getValue(), // Zip

        form.getRange("B24").getValue(), // Occupation
        form.getRange("E24").getValue(), // Marital Status

        form.getRange("H24").getValue(), // Join Date

        form.getRange("B26").getValue(), // Status
        form.getRange("E26").getValue(), // Bibhag

        form.getRange("B31").getValue(), // Emergency Contact
        form.getRange("E31").getValue(), // Emergency Phone
        form.getRange("G31").getValue(), // Parent Guardian

        form.getRange("B33").getValue(), // Notes

        createdDate // Keep original Created Date

      ];


      members
        .getRange(rowNumber, 1, 1, 24)
        .setValues([updatedRow]);


      if (activity) {

        activity.appendRow([

  new Date(),

  Session.getActiveUser().getEmail(),

  "Member Updated",

  memberID,

  form.getRange("H14").getValue(),

  "Member information updated"

]);

      }


      ui.alert(
        "✅ Member Updated Successfully!\n\n" +
        memberID
      );


      return;

    }

  }


  ui.alert(
    "Member not found:\n\n" + memberID
  );

}