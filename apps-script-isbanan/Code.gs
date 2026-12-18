// =================================================================
// Isbanan – bemanning vintern 2026–2027
//
// Kalkylarket "Backend: Isbanan" (flik Blad1) styr allt:
//   A Datum (ÅÅÅÅ-MM-DD) | B Dag | C Arbetstid | D Person 1 | E Person 2
//   F E-post 1 | G E-post 2   (skapas automatiskt vid första bokningen)
//
// Lägg till, ändra eller ta bort datum direkt i arket – sidan läser om arket
// varje gång. Vill du nollställa ett pass: töm D–G på raden.
// =================================================================

const SPREADSHEET_ID = '19O7SQDf4XvChNN1zi2e5WDSk3Ls1FOGFMzD-NfUuDTM';
const SHEET_NAME = 'Blad1';
const TZ = 'Europe/Stockholm';
const SOLO_MARKER = 'ENSAMPASS (låst)';
const DEFAULT_TID = '10:30–15:30';
const SITE_URL = 'https://medlem.sommarteaternystad.com/isbanan.html';
const KONTAKT = ''; // t.ex. 'Telefon 070-123 45 67' – visas i bekräftelsemejlet om det fylls i

const DAGAR = ['söndag', 'måndag', 'tisdag', 'onsdag', 'torsdag', 'fredag', 'lördag'];
const MANADER = ['januari', 'februari', 'mars', 'april', 'maj', 'juni', 'juli', 'augusti', 'september', 'oktober', 'november', 'december'];

// --- ROUTER ---
function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.action === 'getPasses') out = getPasses();
    else if (p.action === 'book') out = bookPass(p);
    else out = { ok: true, service: 'isbanan' };
  } catch (err) {
    Logger.log(err);
    out = { ok: false, success: false, message: 'Ett tekniskt fel uppstod. Försök igen om en stund.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// --- LÄSA PASS ---
function getPasses() {
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const passes = readRows_(getSheet_())
    .filter(r => r.date >= today)
    .sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0))
    .map(r => {
      const s = state_(r);
      const parts = dateParts_(r.date);
      return {
        date: r.date,
        dag: capFirst_(DAGAR[parts.dow]),
        dagMan: parts.d + ' ' + MANADER[parts.m - 1],
        manad: capFirst_(MANADER[parts.m - 1]) + ' ' + parts.y,
        tid: r.tid,
        p1: s.p1,
        p2: s.p2,
        solo: s.solo,
        free: s.free
      };
    });
  return { ok: true, passes: passes };
}

// --- BOKA ---
function bookPass(p) {
  const date = String(p.date || '').trim();
  const fornamn = clean_(p.fornamn);
  const efternamn = clean_(p.efternamn);
  const epost = clean_(p.epost).toLowerCase();
  const mode = p.mode === 'ensam' ? 'ensam' : 'delat';

  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return fail_('Ogiltigt datum.');
  if (!fornamn || !efternamn) return fail_('Fyll i både förnamn och efternamn.');
  if (fornamn.length > 60 || efternamn.length > 60) return fail_('Namnet är för långt.');
  if (epost.length > 120 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(epost)) return fail_('Ange en giltig e-postadress.');
  if (mode === 'ensam' && String(p.over18) !== '1') return fail_('Du måste ha fyllt 18 år för att arbeta ensam.');

  const namn = fornamn + ' ' + efternamn;
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  if (date < today) return fail_('Det passet har redan varit.');

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (e) {
    return fail_('Många bokar just nu – försök igen om en stund.');
  }

  let booked;
  try {
    const sheet = getSheet_();
    const r = readRows_(sheet).filter(x => x.date === date)[0];
    if (!r) return fail_('Passet hittades inte.');

    if ([r.e1, r.e2].some(x => String(x).trim().toLowerCase() === epost)) {
      return fail_('Du är redan bokad på det här passet.');
    }

    const s = state_(r);
    if (s.solo) return fail_('Det här passet är redan bokat som ensampass.');

    ensureHeaders_(sheet);

    if (mode === 'ensam') {
      if (s.p1 || s.p2) {
        return fail_('Någon har redan bokat en plats på det här passet, så du kan inte ta hela passet själv. Boka en delad plats istället.');
      }
      sheet.getRange(r.row, 4, 1, 4).setNumberFormat('@').setValues([[namn, SOLO_MARKER, epost, '']]);
    } else {
      if (s.free === 0) return fail_('Tyvärr – passet är redan fullbokat.');
      if (s.staleLock) sheet.getRange(r.row, 5).setValue('');
      const col = !s.p1 ? 4 : 5; // D eller E
      sheet.getRange(r.row, col).setNumberFormat('@').setValue(namn);
      sheet.getRange(r.row, col + 2).setNumberFormat('@').setValue(epost);
    }
    booked = { date: date, tid: r.tid, mode: mode, fornamn: fornamn, namn: namn, epost: epost };
  } finally {
    lock.releaseLock();
  }

  try {
    sendConfirmation_(booked);
    return { success: true, message: 'Tack ' + fornamn + '! Passet är bokat – en bekräftelse är skickad till ' + epost + '.' };
  } catch (err) {
    Logger.log(err);
    return { success: true, message: 'Passet är bokat, men vi kunde inte skicka bekräftelsemejlet. Notera datum och tid: ' + longDate_(date) + ', ' + booked.tid + '.' };
  }
}

// --- HJÄLPFUNKTIONER ---
function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}

function readRows_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const range = sheet.getRange(1, 1, lastRow, 7);
  const values = range.getValues();
  const display = range.getDisplayValues();
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const date = normDate_(values[i][0]);
    if (!date) continue;
    rows.push({
      row: i + 1,
      date: date,
      tid: String(display[i][2]).trim() || DEFAULT_TID,
      p1: String(values[i][3]).trim(),
      p2: String(values[i][4]).trim(),
      e1: String(values[i][5]).trim(),
      e2: String(values[i][6]).trim()
    });
  }
  return rows;
}

// Ensampass = Person 1 ifylld + Person 2 = SOLO_MARKER. En kvarglömd markör utan Person 1 räknas som ledig.
function state_(r) {
  const solo = !!r.p1 && r.p2 === SOLO_MARKER;
  const staleLock = !r.p1 && r.p2 === SOLO_MARKER;
  const p2 = solo || staleLock ? '' : r.p2;
  return {
    solo: solo,
    staleLock: staleLock,
    p1: r.p1,
    p2: p2,
    free: solo ? 0 : (r.p1 ? 0 : 1) + (p2 ? 0 : 1)
  };
}

function ensureHeaders_(sheet) {
  if (!sheet.getRange(1, 6).getValue()) {
    sheet.getRange(1, 6, 1, 2).setValues([['E-post 1', 'E-post 2']]);
  }
}

function normDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const m = String(v).trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}

function dateParts_(s) {
  const a = s.split('-').map(Number);
  return { y: a[0], m: a[1], d: a[2], dow: new Date(Date.UTC(a[0], a[1] - 1, a[2])).getUTCDay() };
}

function longDate_(s) {
  const p = dateParts_(s);
  return DAGAR[p.dow] + ' ' + p.d + ' ' + MANADER[p.m - 1] + ' ' + p.y;
}

function capFirst_(s) { return s.charAt(0).toUpperCase() + s.slice(1); }
function clean_(v) { return String(v || '').replace(/\s+/g, ' ').trim(); }
function fail_(msg) { return { success: false, message: msg }; }
function esc_(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function calendarLink_(date, tid) {
  const m = String(tid).match(/(\d{1,2})[:.](\d{2})\s*[–—-]\s*(\d{1,2})[:.](\d{2})/);
  if (!m) return '';
  const hhmm = (h, mi) => ('0' + h).slice(-2) + mi + '00';
  const ymd = date.replace(/-/g, '');
  return 'https://www.google.com/calendar/render?action=TEMPLATE'
    + '&text=' + encodeURIComponent('Isbanan – skridskoutlåning')
    + '&dates=' + ymd + 'T' + hhmm(m[1], m[2]) + '/' + ymd + 'T' + hhmm(m[3], m[4])
    + '&ctz=' + encodeURIComponent(TZ)
    + '&location=' + encodeURIComponent('Bollen, Ystad (ingång från Jennygatan)')
    + '&details=' + encodeURIComponent('På plats 10.30. Skridskoutlåningen håller öppet 11.00–15.00. Efter 15.00 plockar ni undan, städar och stänger.');
}

// --- E-POST ---
function sendConfirmation_(b) {
  const solo = b.mode === 'ensam';
  const datumLang = longDate_(b.date);
  const datumKort = dateParts_(b.date).d + ' ' + MANADER[dateParts_(b.date).m - 1];
  const ersattning = solo ? '1 000 kr' : '500 kr';
  const upplagg = solo
    ? 'Du arbetar ensam och får dubbel ersättning'
    : 'Du delar passet med en annan person';
  const upplaggInfo = solo
    ? 'Du har tagit hela passet själv – ingen annan kan boka det.'
    : 'Ni är två personer per pass. Vem du arbetar med ser du på bokningssidan så fort den personen anmält sig.';
  const cal = calendarLink_(b.date, b.tid);
  const kontaktRad = KONTAKT ? '<p style="margin:8px 0 0;font-size:13px;color:#7c2d12;">' + esc_(KONTAKT) + '</p>' : '';

  const row = (label, value, bg) =>
    '<tr style="background:' + bg + ';"><td style="padding:14px 18px;border-bottom:1px solid #e2e8f0;">'
    + '<span style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:0.07em;color:#64748b;">' + label + '</span>'
    + '<div style="font-size:16px;font-weight:700;color:#0f172a;margin-top:4px;">' + value + '</div></td></tr>';

  const html = '<!DOCTYPE html><html lang="sv"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>'
    + '<body style="margin:0;padding:0;background:#eef2f6;font-family:\'Helvetica Neue\',Helvetica,Arial,sans-serif;">'
    + '<table width="100%" cellpadding="0" cellspacing="0" style="background:#eef2f6;padding:40px 16px;"><tr><td align="center">'
    + '<table width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;background:#ffffff;border-radius:20px;overflow:hidden;box-shadow:0 4px 32px rgba(15,23,42,0.10);">'

    + '<tr><td style="background:#0e7490;background:linear-gradient(140deg,#164e63 0%,#0891b2 100%);padding:40px;text-align:center;">'
    + '<p style="margin:0 0 12px;font-size:40px;">⛸️</p>'
    + '<h1 style="margin:0;color:#ffffff;font-size:24px;font-weight:800;letter-spacing:-0.5px;">Bokningsbekräftelse</h1>'
    + '<p style="margin:10px 0 0;color:rgba(255,255,255,0.8);font-size:14px;">Tack ' + esc_(b.fornamn) + ' – vi ser fram emot att ha dig med på Isbanan!</p>'
    + '</td></tr>'

    + '<tr><td style="padding:36px 40px 0;">'
    + '<p style="margin:0 0 4px;font-size:11px;font-weight:800;text-transform:uppercase;letter-spacing:0.1em;color:#0891b2;">DITT PASS</p>'
    + '<table width="100%" cellpadding="0" cellspacing="0" style="border:1.5px solid #e2e8f0;border-radius:12px;overflow:hidden;margin-top:12px;">'
    + row('Datum', esc_(capFirst_(datumLang)), '#f8fafc')
    + row('Arbetstid', esc_(b.tid), '#ffffff')
    + row('Plats', 'Bollen, den tidigare biljettluckan<br><span style="font-size:13px;font-weight:600;color:#475569;">Ingång från Jennygatan</span>', '#f8fafc')
    + row('Upplägg', esc_(upplagg) + '<br><span style="font-size:13px;font-weight:600;color:#475569;">Ersättning: ' + ersattning + ' (inkl. semesterersättning, före skatt)</span>', '#ffffff')
    + '</table>'
    + '<p style="margin:14px 0 0;font-size:13px;color:#475569;line-height:1.6;">' + esc_(upplaggInfo) + '</p>'
    + '</td></tr>'

    + '<tr><td style="padding:24px 40px 0;">'
    + '<div style="background:#f0f9ff;border:1.5px solid #bae6fd;border-radius:12px;padding:18px 20px;">'
    + '<p style="margin:0 0 6px;font-size:13px;font-weight:800;color:#075985;">Så här ser dagen ut</p>'
    + '<p style="margin:0;font-size:13px;color:#0c4a6e;line-height:1.8;">'
    + '<b>10.30</b> – på plats för förberedelser<br>'
    + '<b>11.00–15.00</b> – skridskoutlåningen håller öppet<br>'
    + '<b>Efter 15.00</b> – plocka undan, städa och stäng. När ni är klara får ni gå hem.'
    + '</p></div></td></tr>'

    + '<tr><td style="padding:24px 40px 0;">'
    + '<div style="background:#fff7ed;border:1.5px solid #fed7aa;border-radius:12px;padding:18px 20px;">'
    + '<p style="margin:0 0 6px;font-size:14px;font-weight:800;color:#9a3412;">Passet går inte att avboka</p>'
    + '<p style="margin:0;font-size:13px;color:#7c2d12;line-height:1.7;">När du anmäler dig förbinder du dig att arbeta passet. Får du förhinder ansvarar du själv för att hitta en ersättare och meddela Hannes. Vid sjukdom eller akuta förhinder kontaktar du oss så snart som möjligt – kommunen och besökarna räknar med oss.</p>'
    + kontaktRad
    + '</div></td></tr>'

    + '<tr><td style="padding:28px 40px 0;text-align:center;">'
    + (cal ? '<a href="' + cal + '" style="display:inline-block;background:#0f172a;color:#ffffff;text-decoration:none;padding:14px 30px;border-radius:10px;font-size:14px;font-weight:700;margin:0 4px 10px;">📅 Lägg till i Google Calendar</a>' : '')
    + '<a href="' + SITE_URL + '" style="display:inline-block;background:#ffffff;border:1.5px solid #cbd5e1;color:#0f172a;text-decoration:none;padding:12px 24px;border-radius:10px;font-size:14px;font-weight:700;margin:0 4px 10px;">Se alla pass och vem som bokat</a>'
    + '</td></tr>'

    + '<tr><td style="padding:28px 40px 36px;text-align:center;">'
    + '<p style="margin:0;font-size:12px;color:#94a3b8;">Sommarteatern Ystad &nbsp;·&nbsp; Bemanning Isbanan 2026–2027</p>'
    + '</td></tr>'
    + '</table></td></tr></table></body></html>';

  const text = 'Bokningsbekräftelse – Isbanan\n\n'
    + 'Hej ' + b.fornamn + '! Du är bokad på:\n'
    + capFirst_(datumLang) + ', ' + b.tid + '\n'
    + 'Plats: Bollen, tidigare biljettluckan (ingång från Jennygatan)\n'
    + upplagg + ' – ersättning ' + ersattning + ' (före skatt).\n\n'
    + 'Passet går inte att avboka. Får du förhinder ansvarar du själv för att hitta en ersättare och meddela Hannes.\n'
    + (KONTAKT ? KONTAKT + '\n' : '')
    + '\n' + SITE_URL;

  MailApp.sendEmail({
    to: b.epost,
    subject: '✅ Bokningsbekräftelse – Isbanan ' + datumKort,
    body: text,
    htmlBody: html,
    name: 'Sommarteatern Ystad'
  });
}
