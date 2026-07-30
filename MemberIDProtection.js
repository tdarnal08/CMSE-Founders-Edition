/**
 * =====================================================
 * MEMBER ID PROTECTION
 * HBC MANAGEMENT SYSTEM
 * =====================================================
 */


function protectMemberIDs() {

  const ss = SpreadsheetApp.getActive();

  const sheet =
    ss.getSheetByName(HBC_CONFIG.SHEETS.MEMBER_FORM);


  if (!sheet) {

    SpreadsheetApp.getUi()
      .alert("Member Form not found.");

    return;

  }


  // Remove old ID protections first

  const protections =
    sheet.getProtections(
      SpreadsheetApp.ProtectionType.RANGE
    );


  protections.forEach(function(p){

    if (
      p.getDescription() ===
      "System Generated Member ID"
    ) {

      p.remove();

    }

  });



  const idRanges = [

    sheet.getRange("B12"),
    sheet.getRange("E12")

  ];



  idRanges.forEach(function(range){

    const protection =
      range.protect()
        .setDescription(
          "System Generated Member ID"
        );


    protection.setWarningOnly(false);


    // Allow current owner to keep access
    // (Google requires owner access)

  });



  SpreadsheetApp.getUi()
    .alert(
      "✅ Member ID and Family ID protection applied."
    );

}