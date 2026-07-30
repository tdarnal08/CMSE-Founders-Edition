/**
 * =====================================================
 * DONATION SUMMARY
 * HBC Management System
 * =====================================================
 */

function getMemberDonationSummary(memberID) {

  const ss = SpreadsheetApp.getActive();

  const donations = ss.getSheetByName("🟡 Donations");

  if (!donations) {

    return {
      lifetimeGiving: 0,
      lastDonation: "",
      recentDonations: ""
    };

  }

  const data = donations.getDataRange().getValues();

  let total = 0;
  let latestDate = null;
  let history = [];

  for (let i = 1; i < data.length; i++) {

    const row = data[i];

    if (String(row[2]).trim() !== String(memberID).trim()) {
      continue;
    }

    const date = row[1];
    const type = row[4];
    const amount = Number(row[5]) || 0;

    total += amount;

    if (date instanceof Date) {

      if (!latestDate || date > latestDate) {
        latestDate = date;
      }

    }

    history.push({
      date: date,
      type: type,
      amount: amount
    });

  }

  history.sort(function(a, b) {

    return new Date(b.date) - new Date(a.date);

  });

  const recent = history
    .slice(0, 5)
    .map(function(item) {

      const d = Utilities.formatDate(
        new Date(item.date),
        Session.getScriptTimeZone(),
        "M/d/yy"
      );

      return d +
        " - " +
        item.type +
        " - $" +
        item.amount.toFixed(2);

    })
    .join("\n");

  return {

    lifetimeGiving: total,

    lastDonation: latestDate,

    recentDonations: recent

  };

}