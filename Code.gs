/* Orion Count NC: saves counts to this Google Sheet and sends them to the map.
   Setup steps are in SETUP.md. */
const COUNTIES = ["Alamance","Alexander","Alleghany","Anson","Ashe","Avery","Beaufort","Bertie","Bladen","Brunswick","Buncombe","Burke","Cabarrus","Caldwell","Camden","Carteret","Caswell","Catawba","Chatham","Cherokee","Chowan","Clay","Cleveland","Columbus","Craven","Cumberland","Currituck","Dare","Davidson","Davie","Duplin","Durham","Edgecombe","Forsyth","Franklin","Gaston","Gates","Graham","Granville","Greene","Guilford","Halifax","Harnett","Haywood","Henderson","Hertford","Hoke","Hyde","Iredell","Jackson","Johnston","Jones","Lee","Lenoir","Lincoln","Macon","Madison","Martin","McDowell","Mecklenburg","Mitchell","Montgomery","Moore","Nash","New Hanover","Northampton","Onslow","Orange","Pamlico","Pasquotank","Pender","Perquimans","Person","Pitt","Polk","Randolph","Richmond","Robeson","Rockingham","Rowan","Rutherford","Sampson","Scotland","Stanly","Stokes","Surry","Swain","Transylvania","Tyrrell","Union","Vance","Wake","Warren","Washington","Watauga","Wayne","Wilkes","Wilson","Yadkin","Yancey"];
const SHEET_ID = '1Ub7QafPIuctpAHFCr_HLzZ7Rk5AFULgD21fZ19SWEnY'; // the "Orion Count data" sheet
const HEAD = ['id', 'type', 'time_utc', 'county', 'average_count', 'clouds', 'on_map'];

function sheet_() {
  const book = SpreadsheetApp.openById(SHEET_ID);
  let s = book.getSheetByName('data');
  if (!s) { s = book.insertSheet('data'); s.appendRow(HEAD); s.setFrozenRows(1); }
  return s;
}

function reply_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// The map reads from here. Ids stay private, and times are rounded down to the hour.
function doGet() {
  const counts = [], lights = [];
  sheet_().getDataRange().getValues().slice(1).forEach(r => {
    const d = new Date(r[2]);
    if (isNaN(d) || COUNTIES.indexOf(r[3]) < 0) return;
    d.setUTCMinutes(0, 0, 0);
    const t = d.toISOString();
    if (r[1] === 'light') lights.push({ county: r[3], t: t });
    else counts.push({ county: r[3], t: t, n: Number(r[4]), clouds: Number(r[5]), ok: r[6] === 'yes' });
  });
  return reply_({ counts: counts, lights: lights });
}

// New counts arrive here. Anything that does not look right is refused.
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.web) return reply_({ ok: true });                       // hidden field: only bots fill it in
    if (!/^[0-9a-f]{24}$/.test(b.id)) throw new Error('That count could not be read.');
    lock.waitLock(10000);
    const s = sheet_();

    if (b.type === 'undo') {
      const ids = s.getDataRange().getValues().map(r => r[0]);
      const i = ids.indexOf(b.id);
      if (i > 0) s.deleteRow(i + 1);
      return reply_({ ok: true });
    }

    const cache = CacheService.getScriptCache();
    const used = Number(cache.get('recent') || 0);
    if (used >= 60) throw new Error('A lot of counts are coming in. Try again in a minute.');
    cache.put('recent', String(used + 1), 60);

    const t = new Date(b.t), now = Date.now();
    if (COUNTIES.indexOf(b.county) < 0) throw new Error('Choose a North Carolina county.');
    if (isNaN(t) || t > now + 600000 || t < now - 366 * 86400000) throw new Error('Check the time of your count.');
    if (b.type === 'light') {
      s.appendRow([b.id, 'light', t.toISOString(), b.county, '', '', '']);
    } else {
      const n = b.n, c = b.clouds;
      if (b.type !== 'count' || typeof n !== 'number' || !(n >= 0 && n <= 110) || [0, 1, 2].indexOf(c) < 0) throw new Error('Check your count.');
      s.appendRow([b.id, 'count', t.toISOString(), b.county, n, c, b.ok === true && c === 0 ? 'yes' : 'no']);
    }
    return reply_({ ok: true });
  } catch (x) {
    return reply_({ ok: false, error: x.message });
  } finally {
    lock.releaseLock();
  }
}
