/**
 * ==========================================================
 * Community Management System Enterprise (CMSE)
 * Flagship Implementation: Hindu Biswakarma Community, U.S.A.
 * ----------------------------------------------------------
 * Module : Member Loader
 * File   : MemberLoader.gs
 * Version: 3.1.1
 * Status : Development
 * ==========================================================
 */

const CMSE_FORM = {

  MODE_CELL: "J2",

  ROW_CELL: "J3",

  MODE_NEW: "NEW",

  MODE_EDIT: "EDIT"

};


/**
 * Initializes Member Form for NEW member entry.
 */
function initializeMemberForm() {

  const ss = SpreadsheetApp.getActive();

  const form =
    ss.getSheetByName(HBC_CONFIG.SHEETS.MEMBER_FORM);

  form.getRange(CMSE_FORM.MODE_CELL)
      .setValue(CMSE_FORM.MODE_NEW);

  form.getRange(CMSE_FORM.ROW_CELL)
      .clearContent();

}


/**
 * Returns TRUE when Member Form
 * is editing an existing member.
 */
function isEditMode() {

  const ss = SpreadsheetApp.getActive();

  const form =
    ss.getSheetByName(HBC_CONFIG.SHEETS.MEMBER_FORM);

  return form
    .getRange(CMSE_FORM.MODE_CELL)
    .getValue() === CMSE_FORM.MODE_EDIT;

}


/**
 * Stores the row currently being edited.
 */
function setEditRow(rowNumber) {

  const ss = SpreadsheetApp.getActive();

  const form =
    ss.getSheetByName(HBC_CONFIG.SHEETS.MEMBER_FORM);

  form.getRange(CMSE_FORM.MODE_CELL)
      .setValue(CMSE_FORM.MODE_EDIT);

  form.getRange(CMSE_FORM.ROW_CELL)
      .setValue(rowNumber);

}


/**
 * Returns spreadsheet row being edited.
 */
function getEditRow() {

  const ss = SpreadsheetApp.getActive();

  const form =
    ss.getSheetByName(HBC_CONFIG.SHEETS.MEMBER_FORM);

  return Number(
    form.getRange(CMSE_FORM.ROW_CELL).getValue()
  );

}