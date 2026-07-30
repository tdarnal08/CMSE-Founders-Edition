/**
 * =====================================================
 * SETTINGS MODULE
 * HBC MANAGEMENT SYSTEM
 * Version 1.2
 * =====================================================
 *
 * Central settings manager.
 *
 * Reads configuration from:
 * ⚙️ Settings
 *
 * The Settings sheet may contain:
 *
 * Section headers
 * Blank rows
 * Setting / Value headers
 * Actual settings
 *
 * The system automatically ignores
 * non-setting rows.
 *
 * =====================================================
 */


/**
 * =====================================================
 * GET ONE SETTING
 * =====================================================
 */
function getHBCSetting(settingName) {

  const ss =
    SpreadsheetApp.getActive();


  const settingsSheet =
    ss.getSheetByName("⚙️ Settings");


  if (!settingsSheet) {

    return "";

  }


  const data =
    settingsSheet
      .getDataRange()
      .getValues();


  const target =
    String(settingName)
      .trim()
      .toLowerCase();


  for (
    let i = 0;
    i < data.length;
    i++
  ) {


    const setting =
      String(data[i][0] || "")
        .trim()
        .toLowerCase();


    const value =
      data[i][1];


    /*
     * Ignore:
     *
     * Blank rows
     * Section headers
     * "Setting" header rows
     */


    if (!setting) {

      continue;

    }


    if (
      setting === "setting"
    ) {

      continue;

    }


    if (
      setting === target
    ) {

      return value;

    }

  }


  return "";

}


/**
 * =====================================================
 * GET ALL HBC SETTINGS
 * =====================================================
 */
function getHBCSettings() {

  return {

    // ORGANIZATION

    organizationName:
      getHBCSetting(
        "Organization Name"
      ),

    organizationAddress:
      getHBCSetting(
        "Organization Address"
      ),

    phoneEmail:
      getHBCSetting(
        "Phone / Email"
      ),

    taxStatus:
      getHBCSetting(
        "Tax Status"
      ),

    ein:
      getHBCSetting(
        "EIN"
      ),


    // BRANDING

    leftLogo:
      getHBCSetting(
        "Left Logo"
      ),

    rightLogo:
      getHBCSetting(
        "Right Logo"
      ),

    primaryColor:
      getHBCSetting(
        "Primary Color"
      ),

    accentColor:
      getHBCSetting(
        "Accent Color"
      ),

    backgroundColor:
      getHBCSetting(
        "Background Color"
      ),


    // RECEIPTS

    receiptThankYou:
      getHBCSetting(
        "Receipt Thank You Message"
      ),

    receiptDisclaimer:
      getHBCSetting(
        "Receipt Disclaimer"
      ),


    // SYSTEM

    systemName:
      getHBCSetting(
        "System Name"
      ),

    subtitle:
      getHBCSetting(
        "Subtitle"
      ),

    version:
      getHBCSetting(
        "Version"
      ),

    currency:
      getHBCSetting(
        "Currency"
      ),

    dateFormat:
      getHBCSetting(
        "Date Format"
      ),


    // ID PREFIXES

    memberPrefix:
      getHBCSetting(
        "Member Prefix"
      ),

    familyPrefix:
      getHBCSetting(
        "Family Prefix"
      ),

    donationPrefix:
      getHBCSetting(
        "Donation Prefix"
      ),

    receiptPrefix:
      getHBCSetting(
        "Receipt Prefix"
      )

  };

}


/**
 * =====================================================
 * ORGANIZATION INFORMATION
 * =====================================================
 */
function getHBCOrganizationInfo() {

  const settings =
    getHBCSettings();


  return {

    name:
      settings.organizationName,

    address:
      settings.organizationAddress,

    phoneEmail:
      settings.phoneEmail,

    taxStatus:
      settings.taxStatus,

    ein:
      settings.ein

  };

}


/**
 * =====================================================
 * BRANDING INFORMATION
 * =====================================================
 */
function getHBCBranding() {

  const settings =
    getHBCSettings();


  return {

    leftLogo:
      settings.leftLogo,

    rightLogo:
      settings.rightLogo,

    primaryColor:
      settings.primaryColor,

    accentColor:
      settings.accentColor,

    backgroundColor:
      settings.backgroundColor

  };

}


/**
 * =====================================================
 * RECEIPT SETTINGS
 * =====================================================
 */
function getHBCReceiptSettings() {

  const settings =
    getHBCSettings();


  return {

    thankYou:
      settings.receiptThankYou,

    disclaimer:
      settings.receiptDisclaimer

  };

}