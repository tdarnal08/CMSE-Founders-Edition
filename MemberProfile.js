/**
 * =====================================================
 * MEMBER PROFILE MODULE
 * HBC Management System
 * Version 2.1
 * Read Only
 * =====================================================
 */


function viewMemberProfile() {

  const ui = SpreadsheetApp.getUi();


  const response = ui.prompt(
    "👤 Member Profile",
    "Enter Member ID:",
    ui.ButtonSet.OK_CANCEL
  );


  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }


  const memberID = response.getResponseText()
    .toString()
    .trim()
    .toLowerCase();


  const ss = SpreadsheetApp.getActive();

  const members = ss.getSheetByName("🟢 Members");


  if (!members) {

    ui.alert("Members database sheet not found.");
    return;

  }


  const data = members.getDataRange().getValues();


  for (let i = 1; i < data.length; i++) {


    const row = data[i];


    if (String(row[0]).toLowerCase() === memberID) {


      const profile =

      "👤 MEMBER PROFILE\n\n" +

      "Name:\n" +
      row[4] +

      "\n\nMember ID:\n" +
      row[0] +

      "\n\nFamily ID:\n" +
      row[1] +

      "\n\nStatus:\n" +
      row[17] +

      "\n\nPhone:\n" +
      row[8] +

      "\n\nEmail:\n" +
      row[9] +

      "\n\nAddress:\n" +
      row[10] +

      "\n" +
      row[11] + ", " +
      row[12] + " " +
      row[13] +

      "\n\nJoined:\n" +
      row[16];


      ui.alert(profile);

      return;

    }

  }


  ui.alert(
    "No member found for:\n\n" +
    memberID
  );

}