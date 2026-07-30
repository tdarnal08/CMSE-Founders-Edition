/**
 * =====================================================
 * MEMBER FORM PROTECTION SETUP
 * HBC MANAGEMENT SYSTEM
 * Version 1.0
 * =====================================================
 *
 * Protects labels and keeps only input fields editable.
 * Member ID and Family ID remain system-controlled.
 */


function setupMemberFormProtection() {

  const ss = SpreadsheetApp.getActive();

  const sheet =
    ss.getSheetByName(HBC_CONFIG.SHEETS.MEMBER_FORM);


  if (!sheet) {

    SpreadsheetApp.getUi()
      .alert("Member Form sheet not found.");

    return;

  }


  // Remove existing protections first

  const protections =
    sheet.getProtections(
      SpreadsheetApp.ProtectionType.RANGE
    );


  protections.forEach(function(p) {

    p.remove();

  });



  // Protect entire sheet

  const protection =
    sheet.protect()
      .setDescription(
        "Member Form - Labels Protected"
      );


  // Keep only these cells editable

  const editableRanges = [

    "B14","E14","H14",

    "B16","E16","H16",

    "B18","E18",

    "B20",

    "B22","E22","H22",

    "B24","E24","H24",

    "B26","E26",

    "B31","E31","G31",

    "B33"

  ];


  const unprotectedRanges =
    editableRanges.map(function(cell) {

      return sheet.getRange(cell);

    });


  protection.setUnprotectedRanges(
    unprotectedRanges
  );


  // Make sure owner can edit

  if (protection.canDomainEdit()) {

    protection.setDomainEdit(false);

  }


  SpreadsheetApp.getUi()
    .alert(
      "✅ Member Form protection setup complete.\n\n" +
      "Only entry fields are editable."
    );

}