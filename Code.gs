const MY_EMAIL = 'aryandalvi472@gmail.com';
const TEAM = ['Team name', 'Captain game username'];
const MODES = {
  solo:  { slots: 48, fields: ['Name', 'Contact', 'Game username'] },
  duo:   { slots: 24, fields: ['Name', 'Contact', ...TEAM, 'Teammate username'] },
  squad: { slots: 12, fields: ['Name', 'Contact', ...TEAM, '2nd player username', '3rd player username', '4th player username'] }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Match registration')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// The page only ever receives counts, never other players' details.
function getInfo() {
  const info = {};
  for (const mode in MODES) {
    const m = MODES[mode];
    const next = next_(sheet_(mode), m.slots);
    info[mode] = { fields: m.fields, slots: m.slots, taken: next.slot - 1, match: next.match };
  }
  return info;
}

// shownMatch is optional: the match number the player saw on the page.
function register(mode, values, shownMatch) {
  if (!Object.prototype.hasOwnProperty.call(MODES, mode)) throw new Error('Choose solo, duo or squad.');
  const m = MODES[mode];
  const clean = m.fields.map((f, i) => String((values || [])[i] || '').trim().slice(0, 60));
  if (clean.some(v => !v)) throw new Error('Fill in every box.');
  if (!/^\d{10}$/.test(clean[1])) throw new Error('Enter a 10-digit phone number.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000); // stops two people getting the same number
  let match, slot;
  try {
    const sh = sheet_(mode);
    ({ match, slot } = next_(sh, m.slots));

    if (shownMatch && Number(shownMatch) !== match) {
      throw new Error('That match is full. Reload the page to book match ' + match + '.');
    }

    // one entry per phone number in each match (columns: Time, Match, No., Name, Contact)
    const phone = v => String(v).replace(/\D/g, '').slice(-10);
    const repeat = sh.getDataRange().getValues().slice(1)
      .some(r => Number(r[1]) === match && phone(r[4]) === phone(clean[1]));
    if (repeat) throw new Error('This phone number is already registered for this match.');

    // the apostrophe stops typed text running as a sheet formula
    sh.appendRow([new Date(), match, slot, ...clean.map(v => "'" + v)]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const body = m.fields.map((f, i) => f + ': ' + clean[i]).join('\n');
  try {
    MailApp.sendEmail(MY_EMAIL, `${mode.toUpperCase()} match ${match}, no. ${slot}`, body);
  } catch (e) {
    console.error(e); // the entry is still saved in the sheet
  }
  return { match, slot, slots: m.slots };
}

// Next number comes from the last row, so deleting a row can't create duplicates.
function next_(sh, slots) {
  const last = sh.getLastRow();
  if (last < 2) return { match: 1, slot: 1 };
  const [match, slot] = sh.getRange(last, 2, 1, 2).getValues()[0].map(Number);
  return slot >= slots ? { match: match + 1, slot: 1 } : { match, slot: slot + 1 };
}

function sheet_(mode) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(mode);
  if (!sh) {
    sh = ss.insertSheet(mode);
    sh.appendRow(['Time', 'Match', 'No.', ...MODES[mode].fields]);
  }
  return sh;
}
