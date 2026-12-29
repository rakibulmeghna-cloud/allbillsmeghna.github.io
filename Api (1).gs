/** Receives requests from the GitHub website. Add this to your Apps Script project. */
var SITE_URL = 'https://rakibulmeghna-cloud.github.io/billsmeghna.github.io/'; // your GitHub page address, used in emails

function doPost(e) {
  // Only these functions can be called from the website
  var api = {
    login: login, logout: logout, getData: getData, saveBill: saveBill, saveBills: saveBills,
    addScan: addScan, getScan: getScan, setStatus: setStatus, setStatusMany: setStatusMany,
    markSeen: markSeen, uploadScan: uploadScan, getScanBox: getScanBox, openScan: openScan,
    deleteBills: deleteBills, sendToAccounts: sendToAccounts, setAccounts: setAccounts,
    getFactories: getFactories, addExpense: addExpense, changeUser: changeUser, deleteExpense: deleteExpense, getExpenses: getExpenses, getUsers: getUsers, inviteUser: inviteUser, linkAdvance: linkAdvance, unlinkAdvance: unlinkAdvance, addAdvance: addAdvance
  };
  var res;
  try {
    var req = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(api, req.fn)) throw new Error('Unknown request.');
    res = { ok: true, data: api[req.fn].apply(null, req.args || []) };
  } catch (err) {
    res = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res))
    .setMimeType(ContentService.MimeType.JSON);
}
