/**
 * HBC Management System
 * Version 1.0 - Foundation
 */

const SHEETS = {

  DASHBOARD: "🔵 Dashboard",

  MEMBER_FORM: "🟢 Member Form",

  MEMBERS: "🟢 Members",

  DONATIONS: "🟡 Donations",

  REPORTS: "🟣 Reports",

  SETTINGS: "⚙️ Settings",

  LISTS: "⚪ Lists",

  ACTIVITY_LOG: "🔴 Activity Log",

  USERS: "Users"

};


function onOpen() {

  SpreadsheetApp.getUi()
    .createMenu("🏛 HBC")
    .addItem("🏠 Dashboard", "openDashboard")
    .addSeparator()
    .addItem("➕ New Member", "newMember")
    .addItem("💾 Save Member", "saveMember")
    .addItem("💰 Record Donation", "recordDonation")
    .addSeparator()
    .addItem("📊 Reports", "openReports")
    .addSeparator()
    .addItem("ℹ About", "showAbout")
    .addToUi();

}


function showAbout() {

  SpreadsheetApp.getUi().alert(
    "HBC Management System\n\n" +
    "Version 1.0 - Foundation\n\n" +
    "Membership & Donation Manager"
  );

}


function openDashboard() {

  const sheet =
    SpreadsheetApp.getActive()
      .getSheetByName(SHEETS.DASHBOARD);

  if (sheet) {
    sheet.activate();
  }

}


function openReports() {

  const sheet =
    SpreadsheetApp.getActive()
      .getSheetByName(SHEETS.REPORTS);

  if (sheet) {
    sheet.activate();
  }

}


function testHBC() {

  SpreadsheetApp.getUi()
    .alert("HBC System is connected!");

    function onOpen() {

  SpreadsheetApp.getUi()
    .createMenu("🏛 HBC")
    .addItem("🏠 Dashboard", "openDashboard")
    .addSeparator()
    .addItem("➕ New Member", "newMember")
    .addItem("💾 Save Member", "saveMember")
    .addItem("💰 Record Donation", "recordDonation")
    .addSeparator()
    .addItem("📊 Reports", "openReports")
    .addSeparator()
    .addItem("ℹ About", "showAbout")
    .addToUi();

  prepareMemberForm();

}

}