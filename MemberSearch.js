/**
 * =====================================================
 * MEMBER SEARCH MODULE
 * HBC Management System
 * Version 2.1
 * Read Only
 * =====================================================
 */


function searchMember() {

  const ui = SpreadsheetApp.getUi();

  const response = ui.prompt(
    "🔍 Search Member",
    "Enter Member ID, Name, Phone, or Email:",
    ui.ButtonSet.OK_CANCEL
  );


  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }


  const searchValue = response.getResponseText()
    .toString()
    .trim()
    .toLowerCase();


  if (!searchValue) {

    ui.alert("Please enter a search value.");
    return;

  }


  const ss = SpreadsheetApp.getActive();

  const members = ss.getSheetByName("🟢 Members");


  if (!members) {

    ui.alert("Members database sheet not found.");
    return;

  }


  const data = members.getDataRange().getValues();


  let found = false;


  for (let i = 1; i < data.length; i++) {


    const row = data[i];


    const memberID = String(row[0]).toLowerCase();
    const firstName = String(row[2]).toLowerCase();
    const lastName = String(row[3]).toLowerCase();
    const fullName = String(row[4]).toLowerCase();
    const phone = String(row[8]).toLowerCase();
    const email = String(row[9]).toLowerCase();


    if (

      memberID.includes(searchValue) ||
      firstName.includes(searchValue) ||
      lastName.includes(searchValue) ||
      fullName.includes(searchValue) ||
      phone.includes(searchValue) ||
      email.includes(searchValue)

    ) {


      found = true;


      ui.alert(

        "👤 Member Found\n\n" +

        "Name: " + row[4] + "\n" +

        "Member ID: " + row[0] + "\n" +

        "Family ID: " + row[1] + "\n" +

        "Phone: " + row[8] + "\n" +

        "Email: " + row[9] + "\n" +

        "Status: " + row[17] + "\n" +

        "Join Date: " + row[16]

      );


      break;

    }

  }


  if (!found) {

    ui.alert(
      "No member found for:\n\n" +
      searchValue
    );

  }

}