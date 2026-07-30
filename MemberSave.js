/**
 * =====================================================
 * MEMBER SAVE MODULE
 * HBC Management System
 * Version 2.5 Stable
 * =====================================================
 *
 * Saves a new member.
 * Automatically generates IDs when needed.
 * Resets the form for the next entry.
 * =====================================================
 */

function saveMember() {

  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();

  const form =
    ss.getSheetByName(HBC_CONFIG.SHEETS.MEMBER_FORM);

  const members =
    ss.getSheetByName(HBC_CONFIG.SHEETS.MEMBERS);

  const activity =
    ss.getSheetByName(HBC_CONFIG.SHEETS.ACTIVITY_LOG);

  if (!form || !members) {

    ui.alert(
      "Member Form or Members sheet not found."
    );

    return;

  }

  //----------------------------------------------------
  // Generate IDs if missing
  //----------------------------------------------------

  let memberID =
    form.getRange("B12").getValue();

  let familyID =
    form.getRange("E12").getValue();

  if (!memberID) {

    memberID = getNextMemberID();

    form.getRange("B12")
      .setValue(memberID);

  }

  if (!familyID) {

    familyID = getNextFamilyID();

    form.getRange("E12")
      .setValue(familyID);

  }

  //----------------------------------------------------
  // Read Form
  //----------------------------------------------------

  const firstName =
    form.getRange("B14").getValue().toString().trim();

  const lastName =
    form.getRange("E14").getValue().toString().trim();

  const fullName =
    (firstName + " " + lastName).trim();

  const gender =
    form.getRange("B16").getValue();

  const dob =
    form.getRange("E16").getValue();

  const age =
    form.getRange("H16").getValue();

  const phone =
    form.getRange("B18").getValue();

  const email =
    form.getRange("E18").getValue();

  const address =
    form.getRange("B20").getValue();

  const city =
    form.getRange("B22").getValue();

  const state =
    form.getRange("E22").getValue();

  const zip =
    form.getRange("H22").getValue();

  const occupation =
    form.getRange("B24").getValue();

  const maritalStatus =
    form.getRange("E24").getValue();

  const joinDate =
    form.getRange("H24").getValue();

  const status =
    form.getRange("B26").getValue();

  const bibhag =
    form.getRange("E26").getValue();

  const emergencyContact =
    form.getRange("B31").getValue();

  const emergencyPhone =
    form.getRange("E31").getValue();

  const parentGuardian =
    form.getRange("G31").getValue();

  const notes =
    form.getRange("B33").getValue();

  //----------------------------------------------------
  // Validation
  //----------------------------------------------------

  if (!firstName) {

    ui.alert(
      "Please enter the member's First Name."
    );

    return;

  }

  //----------------------------------------------------
  // Duplicate Member ID Check
  //----------------------------------------------------

  const data =
    members.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {

    const existingID =
      String(data[i][0]).trim();

    if (
      existingID !== "" &&
      existingID === String(memberID).trim()
    ) {

      ui.alert(
        "Member ID already exists.\n\n" +
        memberID
      );

      return;

    }

  }

  //----------------------------------------------------
  // Save Member
  //----------------------------------------------------

  members.appendRow([

    memberID,
    familyID,

    firstName,
    lastName,
    fullName,

    gender,
    dob,
    age,

    phone,
    email,

    address,

    city,
    state,
    zip,

    occupation,
    maritalStatus,

    joinDate,

    status,
    bibhag,

    emergencyContact,
    emergencyPhone,
    parentGuardian,

    notes,

    new Date()

  ]);

  //----------------------------------------------------
  // Activity Log
  //----------------------------------------------------

  if (activity) {

    activity.appendRow([

      new Date(),

      Session.getActiveUser().getEmail(),

      "Member Created",

      memberID,

      fullName,

      "New member added"

    ]);

  }

  //----------------------------------------------------
  // Success
  //----------------------------------------------------

  ui.alert(

    "✅ Member Saved Successfully!\n\n" +

    fullName +

    "\n\nMember ID: " +

    memberID

  );

  //----------------------------------------------------
  // Reset Form
  //----------------------------------------------------

  form.getRange("B14:H26").clearContent();
  form.getRange("A31:H38").clearContent();

  form.getRange("B12")
      .setValue(getNextMemberID());

  form.getRange("E12")
      .setValue(getNextFamilyID());

  form.getRange("H24")
      .setValue(new Date());

  form.getRange("B26")
      .setValue("Active");

  form.setActiveSelection("B14");

}