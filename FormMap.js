/**
 * =====================================================
 * HBC MANAGEMENT SYSTEM
 * FORM MAP CONFIGURATION
 * Version 2.0
 * =====================================================
 */


const FORM_MAP = {


  MEMBER: {

    MEMBER_ID: "B12",
    FAMILY_ID: "E12",

    FIRST_NAME: "B14",
    LAST_NAME: "E14",
    FULL_NAME: "H14",

    GENDER: "B16",
    DATE_OF_BIRTH: "E16",
    AGE: "H16",

    PHONE: "B18",
    EMAIL: "E18",

    ADDRESS: "B20",

    CITY: "B22",
    STATE: "E22",
    ZIP_CODE: "H22",

    OCCUPATION: "B24",
    MARITAL_STATUS: "E24",
    JOIN_DATE: "H24",

    MEMBERSHIP_STATUS: "B26",
    BIBHAG: "E26",

    EMERGENCY_CONTACT: "B31",
    EMERGENCY_PHONE: "E31",
    PARENT_GUARDIAN: "G31",

    NOTES: "B33",

    LAST_DONATION: "B38",
    LIFETIME_GIVING: "D38",
    RECENT_DONATIONS: "G38"

  },


  DONATION: {

    MEMBER_ID: "B4",
    MEMBER_NAME: "D4",
    DONATION_TYPE: "B6",
    AMOUNT: "D6",
    PAYMENT_METHOD: "F6",
    NOTES: "B8"

  },


  CONSENT: {

    MEMBER_NAME: "",
    EMAIL: "",
    PHONE: "",
    SIGNATURE: "",
    DATE: ""

  }

};



// Compatibility layer
// Keeps existing scripts working

const FORM = FORM_MAP.MEMBER;