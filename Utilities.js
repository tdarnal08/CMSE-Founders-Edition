/**
 * =====================================================
 * HBC MANAGEMENT SYSTEM
 * ID GENERATION UTILITIES
 * Version 2.0
 * =====================================================
 */


function getMembersSheet() {

  const ss = SpreadsheetApp.getActive();

  const sheet = ss.getSheetByName(SHEETS.MEMBERS);

  if (!sheet) {

    SpreadsheetApp.getUi()
      .alert(
        "Members database sheet not found.\n\n" +
        "Expected sheet: " + SHEETS.MEMBERS
      );

    return null;

  }

  return sheet;

}




function getNextMemberID() {

  const sheet = getMembersSheet();

  if (!sheet) return "";


  const lastRow = sheet.getLastRow();


  if (lastRow < 2) {

    return HBC_CONFIG.PREFIX.MEMBER + "000001";

  }


  const values =
    sheet.getRange(2, 1, lastRow - 1, 1)
    .getValues();


  for (let i = values.length - 1; i >= 0; i--) {

    const id = String(values[i][0]).trim();


    if (id.startsWith(HBC_CONFIG.PREFIX.MEMBER)) {

      const number =
        parseInt(
          id.replace(HBC_CONFIG.PREFIX.MEMBER, ""),
          10
        ) + 1;


      return HBC_CONFIG.PREFIX.MEMBER +
        Utilities.formatString("%06d", number);

    }

  }


  return HBC_CONFIG.PREFIX.MEMBER + "000001";

}




function getNextFamilyID() {

  const sheet = getMembersSheet();

  if (!sheet) return "";


  const lastRow = sheet.getLastRow();


  if (lastRow < 2) {

    return HBC_CONFIG.PREFIX.FAMILY + "000001";

  }


  const values =
    sheet.getRange(2, 2, lastRow - 1, 1)
    .getValues();


  for (let i = values.length - 1; i >= 0; i--) {

    const id = String(values[i][0]).trim();


    if (id.startsWith(HBC_CONFIG.PREFIX.FAMILY)) {

      const number =
        parseInt(
          id.replace(HBC_CONFIG.PREFIX.FAMILY, ""),
          10
        ) + 1;


      return HBC_CONFIG.PREFIX.FAMILY +
        Utilities.formatString("%06d", number);

    }

  }


  return HBC_CONFIG.PREFIX.FAMILY + "000001";

}




function getNextDonationID() {

  const sheet =
    SpreadsheetApp
      .getActive()
      .getSheetByName(SHEETS.DONATIONS);


  if (!sheet) return "";


  const lastRow = sheet.getLastRow();


  if (lastRow < 2) {

    return HBC_CONFIG.PREFIX.DONATION + "000001";

  }


  const lastID =
    String(
      sheet.getRange(lastRow, 1).getValue()
    );


  if (!lastID.startsWith(HBC_CONFIG.PREFIX.DONATION)) {

    return HBC_CONFIG.PREFIX.DONATION + "000001";

  }


  const number =
    parseInt(
      lastID.replace(HBC_CONFIG.PREFIX.DONATION, ""),
      10
    ) + 1;


  return HBC_CONFIG.PREFIX.DONATION +
    Utilities.formatString("%06d", number);

}




function getNextReceiptNumber() {

  const sheet =
    SpreadsheetApp
      .getActive()
      .getSheetByName(SHEETS.DONATIONS);


  if (!sheet) return "";


  const lastRow = sheet.getLastRow();


  if (lastRow < 2) {

    return HBC_CONFIG.PREFIX.RECEIPT + "000001";

  }


  const lastReceipt =
    String(
      sheet.getRange(lastRow, 8).getValue()
    );


  if (!lastReceipt.startsWith(HBC_CONFIG.PREFIX.RECEIPT)) {

    return HBC_CONFIG.PREFIX.RECEIPT + "000001";

  }


  const number =
    parseInt(
      lastReceipt.replace(HBC_CONFIG.PREFIX.RECEIPT, ""),
      10
    ) + 1;


  return HBC_CONFIG.PREFIX.RECEIPT +
    Utilities.formatString("%06d", number);

}


