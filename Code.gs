/**
 * Singampalli Voters App -> Google Sheet sync
 *
 * Sheet "Data": one row per voter, row = serial number + 1 (sn 1 -> row 2).
 * Sheet "Users": login log.
 *
 * The app POSTs {ward, sn, name, vid, code, party, by, paid, paidBy, mobile}
 * on every change, and GETs ?ward=N every 30s expecting {m, p, b, g} objects
 * keyed by serial number.
 */

var DATA = 'Data';
var USERS = 'Users';
var HEADERS = ['Serial', 'Ward', 'Name', 'Voter ID', 'Status', 'Party',
               'Marked By', 'Amount Paid', 'Paid By', 'Mobile', 'Updated'];
var STATUS_TE = {
  o: 'అమౌంట్ ఇవ్వాలి',
  p: 'వద్దు',
  d1: 'ఊరు మారిపోయారు',
  d2: 'మృతి చెందారు',
  d3: 'బయట ఊరిలో ఉంటున్నారు'
};
// Column positions (1-based)
var C = {sn: 1, ward: 2, name: 3, vid: 4, code: 5, party: 6, by: 7, paid: 8, paidBy: 9, mobile: 10, updated: 11};
// Hidden helper: raw status code (o / p / d1..d3) kept in column L so the app can read it back
var RAW = 12;

function sheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#FFD21F');
    sh.setFrozenRows(1);
  }
  return sh;
}

function wardSheet_() {
  return sheet_('Wards', ['Ward', 'Locked', 'FixedTime', 'FixedO', 'FixedP', 'FixedD', 'FixedPaid']);
}

function setup() {
  wardSheet_();
  var sh = sheet_(DATA, HEADERS.concat(['StatusCode']));
  sh.hideColumns(RAW);
  sheet_(USERS, ['Time', 'Name', 'Mobile', 'Wards']);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);

    if (d.action === 'login') {
      sheet_(USERS, ['Time', 'Name', 'Mobile', 'Wards'])
        .appendRow([new Date(), d.name || '', "'" + (d.mobile || ''), d.ward || '']);
      return json_({ok: 1});
    }

    if (d.action === 'lock' || d.action === 'fix') {
      var wn = parseInt(d.ward, 10);
      if (!(wn >= 1 && wn <= 12)) return json_({error: 'bad ward'});
      var wsh = wardSheet_();
      wsh.getRange(wn + 1, 1).setValue(wn);
      if (d.action === 'lock') wsh.getRange(wn + 1, 2).setValue(d.locked ? 1 : 0);
      else wsh.getRange(wn + 1, 3, 1, 5).setValues([[d.t, d.o, d.p, d.d, d.g]]);
      return json_({ok: 1});
    }

    var sn = parseInt(d.sn, 10);
    if (!(sn > 0)) return json_({error: 'bad sn'});

    var sh = sheet_(DATA, HEADERS.concat(['StatusCode']));
    var row = sn + 1;
    var code = d.code || '', party = d.party || '', paid = d.paid || '';

    // locked ward: status (code) cannot change, party/paid still can
    if (wardSheet_().getRange(parseInt(d.ward, 10) + 1, 2).getValue() == 1) {
      code = sh.getRange(row, RAW).getValue() || '';
    }

    if (!code && !party && !paid) {
      // everything cleared in the app -> clear the row's data, keep serial/name
      sh.getRange(row, 1, 1, RAW).setValues([[sn, d.ward || '', d.name || '', d.vid || '',
        '', '', '', '', '', '', new Date(), '']]);
    } else {
      sh.getRange(row, 1, 1, RAW).setValues([[
        sn, d.ward || '', d.name || '', d.vid || '',
        STATUS_TE[code] || '', party, d.by || '', paid, d.paidBy || '',
        "'" + (d.mobile || ''), new Date(), code
      ]]);
    }
    return json_({ok: 1});
  } catch (err) {
    return json_({error: String(err)});
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  // ?users=1 -> login log for the main admin: {users:[{t, name, mobile, ward}]}
  if (e && e.parameter && e.parameter.users) {
    var ush = sheet_(USERS, ['Time', 'Name', 'Mobile', 'Wards']);
    var ul = ush.getLastRow();
    var users = [];
    if (ul >= 2) {
      var from = Math.max(2, ul - 1999);
      var uv = ush.getRange(from, 1, ul - from + 1, 4).getValues();
      for (var k = 0; k < uv.length; k++) {
        users.push({
          t: uv[k][0] instanceof Date ? uv[k][0].getTime() : uv[k][0],
          name: String(uv[k][1]),
          mobile: String(uv[k][2]).replace(/^'/, ''),
          ward: String(uv[k][3])
        });
      }
    }
    return json_({users: users});
  }
  var ward = String((e && e.parameter && e.parameter.ward) || '');
  var sh = sheet_(DATA, HEADERS.concat(['StatusCode']));
  var last = sh.getLastRow();
  var out = {m: {}, p: {}, b: {}, g: {}};
  var wn = parseInt(ward, 10);
  if (wn >= 1 && wn <= 12) {
    var wr = wardSheet_().getRange(wn + 1, 1, 1, 7).getValues()[0];
    out.l = wr[1] == 1 ? 1 : 0;
    out.f = wr[2] ? {t: wr[2], o: wr[3], p: wr[4], d: wr[5], g: wr[6]} : null;
  }
  if (last < 2) return json_(out);

  var vals = sh.getRange(2, 1, last - 1, RAW).getValues();
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    var sn = r[C.sn - 1];
    if (!sn || (ward && String(r[C.ward - 1]) !== ward)) continue;
    var code = r[RAW - 1];
    if (code) out.m[sn] = code;
    if (r[C.party - 1]) out.p[sn] = r[C.party - 1];
    if (r[C.by - 1]) out.b[sn] = r[C.by - 1];
    if (r[C.paid - 1]) out.g[sn] = r[C.paidBy - 1] || '✓';
  }
  return json_(out);
}
