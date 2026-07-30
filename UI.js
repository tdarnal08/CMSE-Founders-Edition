/**
 * =====================================================
 * HBC MANAGEMENT SYSTEM ENTERPRISE
 * UI FRAMEWORK
 * =====================================================
 * Version : 3.0.0
 * Module  : Core
 * Purpose : Opens all application dialogs.
 * =====================================================
 */


/**
 * Opens the Professional Member Search Center.
 */
function openMemberSearch() {

  const html = HtmlService
    .createHtmlOutputFromFile("SearchMember")
    .setWidth(900)
    .setHeight(650);

  SpreadsheetApp.getUi().showModalDialog(
    html,
    "HBC Management System Enterprise"
  );

}

/**
 * =====================================================
 * GET MEMBERS FOR SEARCH
 * Returns member list to Search Center
 * =====================================================
 */

function getMembersForSearch() {

  const ss = SpreadsheetApp.getActive();

  const sheet =
    ss.getSheetByName(HBC_CONFIG.SHEETS.MEMBERS);

  if (!sheet) return [];

  const data =
    sheet.getDataRange().getValues();

  const results = [];

  for (let i = 1; i < data.length; i++) {

    const row = data[i];

    results.push({

      memberID: row[0],

      familyID: row[1],

      name: row[4],

      phone: row[8],

      email: row[9],

      status: row[17]

    });

  }

  return results;

}