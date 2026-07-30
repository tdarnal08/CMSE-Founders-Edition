/**
 * =====================================================
 * HBC MASTER ON EDIT AUTOMATION
 * HBC Management System
 * =====================================================
 */


function onEdit(e) {

  const sheet = e.source.getActiveSheet();
  const sheetName = sheet.getName();
  const cell = e.range.getA1Notation();



  // =====================================================
  // MEMBER FORM AUTOMATION
  // =====================================================

  if (sheetName === "🟢 Member Form") {


    // Full Name

    if (cell === "B14" || cell === "E14") {

      const first =
        sheet.getRange("B14").getValue();

      const last =
        sheet.getRange("E14").getValue();


      sheet.getRange("H14")
        .setValue(
          (first + " " + last).trim()
        );

    }



    // Age Calculation

    if (cell === "E16") {

      const dob =
        sheet.getRange("E16").getValue();


      if (dob instanceof Date) {

        const today = new Date();

        let age =
          today.getFullYear() -
          dob.getFullYear();


        const month =
          today.getMonth() -
          dob.getMonth();


        if (
          month < 0 ||
          (month === 0 &&
          today.getDate() < dob.getDate())
        ) {

          age--;

        }


        sheet.getRange("H16")
          .setValue(age);

      }

    }

  }



  // =====================================================
  // DONATION FORM MEMBER LOOKUP
  // =====================================================

  if (sheetName === "🟡 Donation Form") {


    if (cell === "B3") {


      const memberID =
        sheet.getRange("B3").getValue();


      const nameCell =
        sheet.getRange("B4");


      if (!memberID) {

        nameCell.clearContent();
        return;

      }


      const members =
        e.source.getSheetByName("🟢 Members");


      if (!members) {

        nameCell.setValue(
          "Members sheet not found"
        );

        return;

      }


      const data =
        members.getDataRange().getValues();



      for (let i = 1; i < data.length; i++) {


        if (
          String(data[i][0]).trim() ===
          String(memberID).trim()
        ) {


          nameCell.setValue(
            data[i][4]
          );


          return;

        }

      }


      nameCell.setValue(
        "Member not found"
      );


    }

  }

}