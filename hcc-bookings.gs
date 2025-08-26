/***********************************************************
 * Holy Cross Centre — Bookings System
 * v3 — with Whole Centre logic, Admin Overrides, Holds, Invoicing
 ***********************************************************/

/** ===================== INSTALL & MENU ===================== **/
function install() {
  setupSheets_();          // make sure admin tabs exist
  onOpen();

  const formUrl = SpreadsheetApp.getActive().getFormUrl();
  if (!formUrl) throw new Error('No Google Form linked. Link the Form to this Sheet, then run install() again.');
  const formId = formUrl.match(/[-\w]{25,}/)[0];

  // Clear existing triggers
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  // Create triggers
  ScriptApp.newTrigger('onFormSubmitForm').forForm(formId).onFormSubmit().create();
  ScriptApp.newTrigger('dailyDigest').timeBased().atHour(7).everyDays(1).create();
  ScriptApp.newTrigger('dietaryReminders').timeBased().atHour(8).everyDays(1).create();

  SpreadsheetApp.getUi().alert('HCC Booking automation installed.\n\nNext: submit a test booking.');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('HCC Admin')
    .addItem('Apply Admin Changes (selected booking)', 'applyAdminChanges')
    .addItem('Create Holds (selected booking)', 'menuCreateHolds')
    .addSeparator()
    .addItem('Generate Run Sheet (next 7 days)', 'generateRunSheet')
    .addItem('Generate Invoice (selected booking)', 'menuGenInvoice')
    .addSeparator()
    .addItem('Re-check Conflicts (upcoming)', 'recheckConflicts')
    .addToUi();
}

/** ===================== FORM SUBMIT HANDLER ===================== **/
function onFormSubmitForm(e) {
  const ss = SpreadsheetApp.getActive();
  const cfg = readConfig_();
  const capacity = readKeyed_('CAPACITY');
  const resources = readKeyed_('RESOURCES');

  const r = normalizeFromForm_(e);                 // map of question title -> value
  const parsed = parseDates_(r, cfg);              // start, end, nights
  const headcount = calcHeadcount_(r);             // sum Adults/Youth/Children or Total guests
  const bookingId = 'B' + Date.now();              // simple unique id per booking

  // Validate & check conflicts
  const issues = [];
  issues.push(...validateRules_(r, parsed, headcount, capacity, cfg));        // min catering, chapel Sat time
  issues.push(...checkCapacities_(r, capacity));                               // room counts
  issues.push(...checkCalendars_(parsed.start, parsed.end, r, resources));     // resource/whole-centre
  // Optional dorm bed capacity (if capturing it)
  const requestedBeds = Number(String(r['Single B&B (qty)']||'').replace(/[^\d.-]/g,''))||0;
  if (requestedBeds) issues.push(...checkDormBedCapacity_(ss, parsed.start, parsed.end, requestedBeds, capacity));

  // Write rows
  const status = issues.length ? 'Pending — Conflict' : 'Pending';
  const rowIndex = writeBookingRow_(ss, r, parsed, headcount, status, bookingId);  // <— capture row

  // Meals
  const meals = buildMeals_(parsed, r, headcount, cfg);
  appendMeals_(ss, meals, r, bookingId);

  const bookSh = ss.getSheetByName('BOOKINGS');
const header = bookSh.getRange(1,1,1,bookSh.getLastColumn()).getValues()[0];
setStatusAndNote_(bookSh, header, rowIndex, status, issues);

// Log to CONFLICTS tab (one row per issue)
const orgName = r['Organisation / Group name'] || r['Individual name'] || '';
clearConflictsForBooking_(bookingId);
logConflicts_(bookingId, orgName, issues);

  // Email notifications
  // sendConfirmation_(r, parsed, headcount, meals, issues, cfg, bookingId);
}

/** ===================== READERS & HELPERS ===================== **/
function toArray_(v){
  if (Array.isArray(v)) return v;
  if (v == null) return [];
  return String(v).split(',').map(s=>s.trim()).filter(Boolean);
}

function toCsv_(arr){ return (arr||[]).join(', '); }

function readQty_(r, names){
  for (var i = 0; i < names.length; i++) {
    var v = r[names[i]];
    if (v !== undefined && v !== null && String(v).trim() !== '') {
      return Number(String(v).replace(/[^\d.-]/g,'')) || 0;
    }
  }
  return 0;
}

function setStatusAndNote_(sh, header, rowIndex, status, issues){
  const col = header.indexOf('Status') + 1;
  if (col <= 0) return;
  const rng = sh.getRange(rowIndex, col);
  rng.setValue(status);
  const note = issues.length ? 'Conflicts:\n- ' + issues.join('\n- ') : '';
  rng.setNote(note);
}

function clearConflictsForBooking_(bookingId){
  const sh = ensure_(SpreadsheetApp.getActive(), 'CONFLICTS', ["Timestamp","BookingID","Org/Name","Issue","Details"]);
  const vals = sh.getDataRange().getValues();
  if (vals.length <= 1) return; // only header
  const header = vals[0], rows = vals.slice(1);
  const idIdx = header.indexOf('BookingID');
  const keep = rows.filter(r => r[idIdx] !== bookingId);
  sh.clearContents();
  sh.getRange(1,1,1,header.length).setValues([header]);
  if (keep.length) sh.getRange(2,1,keep.length,header.length).setValues(keep);
}

function logConflicts_(bookingId, org, issues){
  if (!issues || !issues.length) return;
  const sh = ensure_(SpreadsheetApp.getActive(), 'CONFLICTS', ["Timestamp","BookingID","Org/Name","Issue","Details"]);
  const rows = issues.map(txt => [new Date(), bookingId, org || '', 'Conflict', String(txt)]);
  sh.getRange(sh.getLastRow()+1, 1, rows.length, rows[0].length).setValues(rows);
}

function readConfig_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('CONFIG');
  const cfg = {};
  sh.getDataRange().getValues().forEach(([k, v]) => { if (k) cfg[String(k).trim()] = v; });
  cfg.MealTimes = {
    Breakfast: cfg['MealTimes_Breakfast'] || '08:00',
    'Morning Tea': cfg['MealTimes_MTea'] || '10:00',
    Lunch: cfg['MealTimes_Lunch'] || '12:30',
    'Afternoon Tea': cfg['MealTimes_ATea'] || '15:00',
    Dinner: cfg['MealTimes_Dinner'] || '18:00',
    Dessert: cfg['MealTimes_Dessert'] || '18:30',
    Supper: cfg['MealTimes_Supper'] || '20:00',
    'Light Supper (schools only)': cfg['MealTimes_Supper'] || '20:00'
  };
  cfg.MinCatering = Number(cfg['MinCatering'] || 20);
  return cfg;
}
function readTable_(name){
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  const vals = sh.getDataRange().getValues();
  if (!vals.length) return [];
  const [h, ...rows] = vals;
  return rows.filter(r => r.some(x => x !== '' && x !== null))
             .map(r => Object.fromEntries(h.map((k,i)=>[k,r[i]])));
}
function readKeyed_(name){ const map={}; readTable_(name).forEach(row=>{ map[row.Key]=row.Value; }); return map; }

function normalizeFromForm_(e) {
  const out = {};
  const resp = e.response;
  out.Timestamp = new Date();
  out.Email = resp.getRespondentEmail && resp.getRespondentEmail();
  out.EditLink = resp.getEditResponseUrl && resp.getEditResponseUrl();
  resp.getItemResponses().forEach(ir => {
    const title = ir.getItem().getTitle();
    const val = ir.getResponse();
    out[title] = Array.isArray(val) ? val.join(', ') : val; // <-- important for checkboxes
  });
  // Support combined date+time questions (e.g. "Arrival details") by
  // splitting them into the legacy separate fields so downstream logic
  // continues to work unchanged.
  const tz = Session.getScriptTimeZone();
  const mapDateTime = (combo, dateKey, timeKey) => {
    const v = out[combo];
    if (v && v instanceof Date) {
      const d = new Date(v);
      // store date part (midnight) and a HH:mm time string
      out[dateKey] = new Date(d.getFullYear(), d.getMonth(), d.getDate());
      out[timeKey] = Utilities.formatDate(d, tz, 'HH:mm');
    }
  };
  mapDateTime('Arrival details', 'Arrival date', 'Arrival time');
  mapDateTime('Departure details', 'Departure date', 'Departure time');
  return out;
}

function parseDates_(r, cfg){
  const dt = (d, t, def='14:30') => {
    const base = new Date(d);
    const [hh,mm] = String(t||def).split(':').map(Number);
    base.setHours(hh||0, mm||0, 0, 0);
    return base;
  };
  const start = dt(r['Arrival date'], r['Arrival time'], '14:30');
  const end   = dt(r['Departure date'], r['Departure time'], '09:00');
  const nights = Math.max(0, Math.round((strip_(end) - strip_(start))/86400000));
  return { start, end, nights };
}
function strip_(d){ const x = new Date(d); x.setHours(0,0,0,0); return x; }

function calcHeadcount_(r){
  const toN = v => Number(String(v||'').replace(/[^\d.-]/g,''))||0;
  return Math.max(1, toN(r['Total guests']));
}

function buildMeals_(parsed, r, count, cfg){
  const sequence = ['Breakfast','Lunch','Dinner','Dessert'];
  const optional = ['Morning Tea','Percolated Coffee (M.Tea)','Afternoon Tea','Percolated Coffee (A.Tea)','Supper','Light Supper (schools only)'];
  const first = r['First meal included'] || 'None';
  const last  = r['Last meal included']  || 'None';

  const rows = [];
  for (let d = strip_(parsed.start); d <= strip_(parsed.end); d = new Date(d.valueOf()+86400000)) {
    let from = (first==='None' && +d===+strip_(parsed.start)) ? 99 : Math.max(sequence.indexOf(first), 0);
    let to   = (last==='None'  && +d===+strip_(parsed.end))   ? -1 : Math.min(sequence.indexOf(last), 3);
    for (let i=from; i<=to; i++) if (i>=0) rows.push({date:new Date(d), meal:sequence[i], count});
    optional.forEach(opt => {
      if (String(r['Catering selections (select all that apply)']||'').includes(opt)) rows.push({date:new Date(d), meal:opt, count});
    });
    if (!String(r['Event type']||'').includes('School')) {
      rows.forEach(m => { if (m.meal==='Light Supper (schools only)') m.meal='Supper'; });
    }
  }
  return rows;
}

/** ===================== VALIDATION & CONFLICTS ===================== **/
function validateRules_(r, parsed, headcount, capacity, cfg){
  const issues = [];
  if ((r['Catering?']||'Yes').includes('Yes') && headcount < cfg.MinCatering) {
    issues.push(`Catering requested for < ${cfg.MinCatering} guests. Please confirm with Centre.`);
  }
  // Chapel not before a certain time on Saturdays
  const wantsChapel = String(r['Spaces requested']).includes('Chapel');
  const sat = strip_(parsed.start).getDay() === 6;
  const [h='09',m='30'] = String(cfg['Chapel_Sat_Earliest']||'09:30').split(':');
  if (wantsChapel && sat) {
    const mins = parsed.start.getHours()*60 + parsed.start.getMinutes();
    if (mins < (Number(h)*60 + Number(m))) issues.push(`Chapel not available before ${cfg['Chapel_Sat_Earliest']} on Saturdays.`);
  }
  return issues;
}

function checkCapacities_(r, cap){
  const get = k => Number(cap[k]||0);
  const qty = title => Number(String(r[title]||'0').replace(/[^\d.-]/g,''))||0;

  const issues = [];

  // Read requested quantities from the form
  const qSingle = qty('Single B&B (qty)');
  const qDoubleBasic = qty('Double B&B (qty)');
  const qEnsuite = qty('Double B&B + Ensuite (qty)');
  const qStudy = qty('Double + Ensuite + Private Study (qty)');

  // --- Single B&B capacity maps to Dorm_Beds ---
  const singleCap = get('Dorm_Beds') || 0;
  if (qSingle > singleCap) {
    issues.push(`Single B&B exceeds bed capacity (${qSingle}/${singleCap}).`);
  }

  // --- Double sub-type caps ---
  const capEnsuite = get('Double_Ensuite'); // 4
  const capStudy   = get('StudySuite');     // 1
  if (qEnsuite > capEnsuite) {
    issues.push(`Double B&B + Ensuite exceeds capacity (${qEnsuite}/${capEnsuite}).`);
  }
  if (qStudy > capStudy) {
    issues.push(`Study Suite exceeds capacity (${qStudy}/${capStudy}).`);
  }

  // --- Total double pool cap (includes all sub-types) ---
  const totalDoublesRequested = qDoubleBasic + qEnsuite + qStudy;
  const capTotalDoubles = get('Double_BB'); // 5
  if (totalDoublesRequested > capTotalDoubles) {
    issues.push(`Total double rooms requested (${totalDoublesRequested}) exceeds capacity (${capTotalDoubles}).`);
  }

  // If the total equals the sum of sub-caps (e.g., 4 + 1),
  // there are effectively no non-ensuite doubles available.
  if (capTotalDoubles === (capEnsuite + capStudy) && qDoubleBasic > 0) {
    issues.push(`No non-ensuite double rooms available; requested ${qDoubleBasic}. Use “Double B&B + Ensuite” or “Study Suite”.`);
  }

  return issues;
}

// Whole Centre aware calendar checks
function checkCalendars_(start, end, r, res){
  const RESOURCE_KEYS = ['Dorms','Chapel','Dining Hall','Chapter','Corbett','La Velle','Morris','Outdoor Picnic Space'];
  const selectedSet = new Set(toArray_(r['Spaces requested']));
  const wantsWhole = selectedSet.has('Whole Centre Day Hire');
  const hasWholeCal = Boolean(res['Whole Centre']);

  let toCheck = [];
  if (wantsWhole) {
    toCheck = RESOURCE_KEYS.slice();
    if (hasWholeCal) toCheck.push('Whole Centre');
  } else {
    const selected = RESOURCE_KEYS.filter(n => selectedSet.has(n));
    toCheck = selected;
    if (hasWholeCal) toCheck.push('Whole Centre'); // block partials if whole-centre booked
  }

  const issues = [];
  toCheck.forEach(name => {
    const id = res[name];
    if (!id) { issues.push(`Calendar missing: ${name}`); return; }
    const cal = CalendarApp.getCalendarById(id);
    if (!cal) { issues.push(`Calendar invalid: ${name}`); return; }
    const evts = cal.getEvents(start, end);
    if (evts.length) issues.push(`Resource busy: ${name}`);
  });
  return issues;
}

/** ===================== WRITE ROWS ===================== **/
function writeBookingRow_(ss, r, parsed, headcount, status, bookingId){
  const sh = ensure_(ss, 'BOOKINGS', ["Timestamp","BookingID","Type","Org/Name","Email","Phone","Arrival","Departure","Nights", "Headcount", "Accommodation (quantities)","Spaces","Catering","Dietaries","Status","EditLink"]);


  // Read using robust helpers (no Dorm beds fallback here)
  const singleQty = readQty_(r, ["Single B&B (qty)", "Single B&B"]);
  const dblQty    = readQty_(r, ["Double B&B (qty)", "Double B&B"]);
  const ensQty    = readQty_(r, ["Double B&B + Ensuite (qty)", "Double B&B + Ensuite"]);
  const studyQty  = readQty_(r, ["Double + Ensuite + Private Study (qty)", "Double + Ensuite + Private Study"]);

  const accom = [
    `Single B&B: ${singleQty}`,
    `Double B&B: ${dblQty}`,
    `Double+Ensuite: ${ensQty}`,
    `StudySuite: ${studyQty}`
  ].join(' | ');

  const org = r['Organisation / Group name'] || r['Individual name'] || '';
  sh.appendRow([new Date(), bookingId, r['Booking type']||'', org, r.Email||r['Billing email']||'', r['Contact phone']||'',
    parsed.start, parsed.end, parsed.nights, headcount,
    accom,
    toCsv_(toArray_(r['Spaces requested'])) || '',
    r['Catering selections (select all that apply)']||'',
    r['Dietary details']||'', '', '', '', '', 
    status,
    r.EditLink||'' ]);
    return sh.getLastRow();
}

function appendMeals_(ss, meals, r, bookingId){
  const sh = ensure_(ss, 'MEALS', ["Date","Meal","Count","BookingID","Org/Name"]);
  const who = r['Organisation / Group name'] || r['Individual name'] || 'Unknown';
  if (!meals.length) return;
  const batch = meals.map(m => [m.date, m.meal, m.count, bookingId, who]);
  sh.getRange(sh.getLastRow()+1, 1, batch.length, batch[0].length).setValues(batch);
}

/** ===================== EMAILS & RUN SHEETS ===================== **/
function sendConfirmation_(r, parsed, headcount, meals, issues, cfg, bookingId){
  const to = [cfg.AdminEmail, cfg.CatererEmail, r.Email].filter(Boolean).join(',');
  const mealPreview = meals.slice(0,20).map(m => `${m.date.toDateString()} – ${m.meal} × ${m.count}`).join('<br>');
  const org = r['Organisation / Group name'] || r['Individual name'] || '';
  const html = `
  <div style="font-family:Arial,sans-serif">
    <h2>Holy Cross Centre – Booking received</h2>
    <p><b>Booking ID:</b> ${bookingId}</p>
    <p><b>Who:</b> ${org}</p>
    <p><b>When:</b> ${parsed.start.toLocaleString()} → ${parsed.end.toLocaleString()} (${parsed.nights} nights)</p>
    <p><b>Headcount:</b> ${headcount}</p>
    ${issues.length ? `<p><b>⚠ Notes:</b><br>${issues.join('<br>')}</p>` : '<p>Availability looks OK (pending staff review).</p>'}
    <p><b>Meals (preview):</b><br>${mealPreview}${meals.length>20?'<br>…':''}</p>
    ${r.EditLink ? `<p>You can update your submission here: <a href="${r.EditLink}">Edit booking</a></p>` : ''}
    <p>We’ll confirm availability shortly.</p>
  </div>`;
  MailApp.sendEmail({to, subject:`HCC Booking received – ${org}`, htmlBody: html});
  logEmail_('Submission receipt', bookingId, org, r.Email, `Issues: ${issues.join('; ')||'None'}`);
}

function dailyDigest(){
  // const cfg = readConfig_();
  // const sh = SpreadsheetApp.getActive().getSheetByName('MEALS');
  // const vals = sh.getDataRange().getValues().slice(1); // skip header
  // const today = strip_(new Date()).valueOf();
  // const in7 = new Date(today + 7*86400000).valueOf();
  // const agg = {};
  // vals.forEach(([date, meal, count]) => {
  //   if (!date || !meal) return;
  //   const t = strip_(date).valueOf();
  //   if (t < today || t > in7) return;
  //   const key = t;
  //   agg[key] = agg[key] || {};
  //   agg[key][meal] = (agg[key][meal]||0) + Number(count||0);
  // });
  // const lines = Object.keys(agg).sort().map(t => {
  //   const d = new Date(Number(t));
  //   const meals = Object.keys(agg[t]).sort().map(m=>`${m}: ${agg[t][m]}`).join(' | ');
  //   return `${d.toDateString()} – ${meals}`;
  // }).join('\n');
  // const body = lines || 'No meals in the next 7 days.';
  // MailApp.sendEmail({to:[cfg.AdminEmail,cfg.CatererEmail].filter(Boolean).join(','), subject:'HCC – Catering digest (next 7 days)', body});
}

function dietaryReminders(){
  // Minimal stub so the daily trigger is safe; expand if/when required.
}

function generateRunSheet(){
  const ss = SpreadsheetApp.getActive();
  const src = ss.getSheetByName('MEALS');
  const dst = ensure_(ss, 'CATERING SCHEDULE', [
    "Date","Breakfast","Morning Tea","Percolated Coffee (M.Tea)","Lunch",
    "Afternoon Tea","Percolated Coffee (A.Tea)","Dinner","Dessert","Supper",
    "Light Supper (schools only)","Total"
  ]);
  dst.clearContents().appendRow([
    "Date","Breakfast","Morning Tea","Percolated Coffee (M.Tea)","Lunch",
    "Afternoon Tea","Percolated Coffee (A.Tea)","Dinner","Dessert","Supper",
    "Light Supper (schools only)","Total"
  ]);

  const rows = src.getDataRange().getValues().slice(1);
  const mealCols = [
    "Breakfast","Morning Tea","Percolated Coffee (M.Tea)","Lunch",
    "Afternoon Tea","Percolated Coffee (A.Tea)","Dinner","Dessert","Supper",
    "Light Supper (schools only)"
  ];
  const map = {};
  rows.forEach(([d, meal, count])=>{
    if (!d || !meal) return;
    const key = strip_(d).toDateString();
    map[key] = map[key] || Object.fromEntries(mealCols.map(m=>[m,0]));
    if (mealCols.includes(meal)) map[key][meal] += Number(count||0);
    if (meal==='Light Supper (schools only)') map[key]['Light Supper (schools only)'] += Number(count||0);
  });

  Object.keys(map).sort((a,b)=> new Date(a)-new Date(b)).forEach(dateStr=>{
    const total = mealCols.reduce((s,m)=> s + (map[dateStr][m]||0), 0);
    dst.appendRow([dateStr, ...mealCols.map(m=>map[dateStr][m]), total]);
  });
}

function recheckConflicts(){
  // Optional: iterate future BOOKINGS and re-run capacity/calendar checks, log into CONFLICTS
}

function logEmail_(kind, bookingId, org, email, details){
  const sh = ensure_(SpreadsheetApp.getActive(), 'EMAIL_LOG', ["Timestamp","Kind","BookingID","Org/Name","Email","Details"]);
  sh.appendRow([new Date(), kind, bookingId, org, email||'', details||'']);
}

/** ===================== UTIL ===================== **/
function ensure_(ss, name, headers){
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (headers && sh.getLastRow()===0) sh.getRange(1,1,1,headers.length).setValues([headers]);
  return sh;
}

function setupSheets_(){
  const ss = SpreadsheetApp.getActive();
  ensure_(ss, 'BOOKINGS', ["Timestamp","BookingID","Type","Org/Name","Email","Phone","Arrival","Departure","Nights","Headcount","Adults","Youth","Children","Accommodation (quantities)","Spaces","Catering","Dietaries","Status","EditLink"]);
  ensure_(ss, 'MEALS', ["Date","Meal","Count","BookingID","Org/Name"]);
  ensure_(ss, 'CATERING SCHEDULE', ["Date","Breakfast","Morning Tea","Percolated Coffee (M.Tea)","Lunch","Afternoon Tea","Percolated Coffee (A.Tea)","Dinner","Dessert","Supper","Light Supper (schools only)","Total"]);
  ensure_(ss, 'EMAIL_LOG', ["Timestamp","Kind","BookingID","Org/Name","Email","Details"]);
  ensure_(ss, 'CONFLICTS', ["Timestamp","BookingID","Org/Name","Issue","Details"]);
  ensure_(ss, 'ADMIN_OVERRIDES', ["BookingID","Override Arrival","Override Arrival Time","Override Departure","Override Departure Time","Override Headcount","Override Spaces","Override Accommodation (quantities)","Override First meal included","Override Last meal included","Override Catering selections","Notes (for customer)","Approved (Yes/No)"]);
  ensure_(ss, 'CHANGES_LOG', ["Timestamp","BookingID","Staff","Field","Old Value","New Value","Notes"]);
  ensure_(ss, 'INVOICE_LINES', ["InvoiceID","BookingID","Date","LineType","ItemType","ItemName","Description","Qty","Unit","UnitPrice","Subtotal","GST","Total","GLCode","CatererKey"]);
  ensure_(ss, 'INVOICES', ["InvoiceID","BookingID","Org/Name","BillToEmail","PO/Reference","IssueDate","DueDate","Subtotal","GST","Total","Status","PDFLink","Notes"]);
}

/** ===================== MENU & CATERER ROUTING ===================== **/
function chooseMenuPackage_(r){
  const pref = r['Preferred menu package (optional)'];
  if (pref) return pref;
  const budget = Number(String(r['Budget per person (optional)']||'').replace(/[^\d.-]/g,''))||0;
  if (!budget) return 'Standard';
  if (budget <= 15) return 'Budget';
  if (budget <= 25) return 'Standard';
  return 'Premium';
}

function readRules_(){
  const rows = readTable_('MENU_RULES').filter(row => String(row.Active).toLowerCase() === 'true');
  rows.forEach(r => {
    r.MinGuests = Number(r.MinGuests||0);
    r.Priority = Number(r.Priority||1);
    r.UnitPriceOverride = String(r.UnitPriceOverride||'').trim();
  });
  return rows;
}

function routeCatererForMeal_(mealType, count, menuPkg, rules, defaultCatererKey){
  const candidates = rules
    .filter(r => r.MealType === mealType && r.MenuPackage === menuPkg)
    .filter(r => count >= r.MinGuests)
    .sort((a,b) => a.Priority - b.Priority);
  if (candidates.length) return candidates[0];
  const fallback = rules
    .filter(r => r.MealType === mealType && r.MinGuests === 0)
    .sort((a,b) => a.Priority - b.Priority)[0];
  if (fallback) return fallback;
  return { CatererKey: defaultCatererKey || 'CAT_STD', UnitPriceOverride: '', MenuPackage: menuPkg, MealType: mealType, MinGuests: 0, Priority: 999, Active: true };
}

function priceFor_(itemType, itemName, pricing, override){
  if (override) return Number(String(override).replace(/[^\d.-]/g,''))||0;
  const row = pricing.find(p => p.ItemType===itemType && p.ItemName===itemName);
  return row ? Number(row.BasePrice||0) : 0;
}

/** ===================== INVOICING ===================== **/
function generateInvoiceForBooking(bookingId){
  const ss = SpreadsheetApp.getActive();
  const cfg = readConfig_();
  const gstRate = Number(cfg['GST_Rate'] || 0.10);

  const pricing = readTable_('PRICING');
  const invoicesSh = ensure_(ss, 'INVOICES', ["InvoiceID","BookingID","Org/Name","BillToEmail","PO/Reference","IssueDate","DueDate","Subtotal","GST","Total","Status","PDFLink","Notes"]);
  const linesSh = ensure_(ss, 'INVOICE_LINES', ["InvoiceID","BookingID","Date","LineType","ItemType","ItemName","Description","Qty","Unit","UnitPrice","Subtotal","GST","Total","GLCode","CatererKey"]);

  // Read booking row
  const bookSh = ss.getSheetByName('BOOKINGS');
  const data = bookSh.getDataRange().getValues();
  const header = data[0]; const rows = data.slice(1);
  const idx = header.indexOf('BookingID');
  const match = rows.find(r => r[idx] === bookingId);
  if (!match) throw new Error('Booking not found: '+bookingId);
  const obj = Object.fromEntries(header.map((k,i)=>[k,match[i]]));

  const org = obj['Org/Name']||'';
  const billEmail = obj['Email'] || '';
  const po = obj['PO/Reference'] || '';
  const nights = Number(obj['Nights']||0);
  const defaultCatererKey = 'CAT_STD';

  const invoiceId = 'INV' + Date.now();

  // ACCOMMODATION lines (parse "Accommodation (quantities)")
  const accomText = String(obj['Accommodation (quantities)']||'');
  const getQty = (label) => {
    const m = accomText.match(new RegExp(label+':\\s*(\\d+)'));
    return m ? Number(m[1]) : 0;
  };
  const accomItems = [
    {item:"Single B&B", unit:"per guest per night", qty: getQty('Single B&B'), type:"Room"},
    {item:"Double B&B", unit:"per room per night", qty: getQty('Double B&B'), type:"Room"},
    {item:"Double B&B + Ensuite", unit:"per room per night", qty: getQty('Double\\+Ensuite|Double B&B \\+ Ensuite'), type:"Room"},
    {item:"Double + Ensuite + Private Study", unit:"per room per night", qty: getQty('StudySuite|Double \\+ Ensuite \\+ Private Study'), type:"Room"},
  ];
  const accomLines = accomItems.filter(i=>i.qty>0).map(i=>{
    const qty = i.qty * nights;
    const unitPrice = priceFor_(i.type, i.item, pricing, '');
    const subtotal = qty * unitPrice;
    const gst = subtotal * gstRate;
    return [invoiceId, bookingId, obj['Arrival'], 'Accommodation', i.type, i.item, `${i.qty} × ${nights} night(s)`, qty, i.unit, unitPrice, subtotal, gst, subtotal+gst, getGL_(pricing, i.type, i.item), "" ];
  });

  // SPACE HIRE lines
  const spaces = String(obj['Spaces']||'').split(',').map(s=>s.trim()).filter(Boolean);
  const spaceLines = spaces.map(sp=>{
    const unitPrice = priceFor_('Space', sp, pricing, '');
    const qty = estimateSpaceDays_(obj['Arrival'], obj['Departure']);
    const subtotal = qty * unitPrice, gst = subtotal*gstRate;
    return [invoiceId, bookingId, obj['Arrival'], 'Space', 'Space', sp, `${qty} day(s)`, qty, 'per day', unitPrice, subtotal, gst, subtotal+gst, getGL_(pricing, 'Space', sp), "" ];
  });

  // CATERING lines
  const rules = readRules_();
  const mealsSh = ss.getSheetByName('MEALS').getDataRange().getValues();
  const mh = mealsSh[0]; const mrows = mealsSh.slice(1).filter(r => r[mh.indexOf('BookingID')]===bookingId);
  const pkg = chooseMenuPackage_({ 'Preferred menu package (optional)': obj['Preferred Menu Package'], 'Budget per person (optional)': obj['Budget per person'] });
  const cateringLines = mrows.map(r=>{
    const date = r[mh.indexOf('Date')]; const mealType = r[mh.indexOf('Meal')]; const count = Number(r[mh.indexOf('Count')]||0);
    const selected = routeCatererForMeal_(mealType, count, pkg, rules, defaultCatererKey);
    const unitPrice = priceFor_('Meal', mealType, pricing, selected.UnitPriceOverride);
    const subtotal = count * unitPrice, gst = subtotal*gstRate;
    return [invoiceId, bookingId, date, 'Catering', 'Meal', mealType, `${mealType} – ${pkg}`, count, 'per guest', unitPrice, subtotal, gst, subtotal+gst, getGL_(pricing, 'Meal', mealType), selected.CatererKey ];
  });

  // Write lines
  const lines = [...accomLines, ...spaceLines, ...cateringLines];
  if (lines.length){
    linesSh.getRange(linesSh.getLastRow()+1, 1, lines.length, lines[0].length).setValues(lines);
  }

  // Totals
  const subtotal = lines.reduce((s, L)=> s + Number(L[10]||0), 0);
  const gst = lines.reduce((s, L)=> s + Number(L[11]||0), 0);
  const total = subtotal + gst;
  const issue = new Date();
  const due = new Date(issue); due.setDate(due.getDate() + Number(cfg['Invoice_DueDays']||14));

  invoicesSh.appendRow([invoiceId, bookingId, org, billEmail, po, issue, due, subtotal, gst, total, 'Draft', '', `Menu=${pkg}`]);

  return invoiceId;
}

function estimateSpaceDays_(arrive, depart){
  const a = new Date(arrive), d = new Date(depart);
  const days = Math.max(1, Math.round((strip_(d) - strip_(a))/86400000) + 1);
  return days;
}

function getGL_(pricing, itemType, itemName){
  const row = pricing.find(p => p.ItemType===itemType && p.ItemName===itemName);
  const notes = row ? String(row.Notes||'') : '';
  const m = notes.match(/GL:\s*(\d+)/i);
  return m ? m[1] : '';
}

/** ===================== ADMIN OVERRIDES / APPROVAL ===================== **/
function readOverrides_(bookingId){
  const sh = SpreadsheetApp.getActive().getSheetByName('ADMIN_OVERRIDES');
  if (!sh) return {};
  const data = sh.getDataRange().getValues();
  const h = data[0], rows = data.slice(1);
  const idx = (n) => h.indexOf(n);
  const row = rows.find(r => r[idx('BookingID')] === bookingId);
  if (!row) return {};
  return Object.fromEntries(h.map((k,i)=>[k, row[i]]));
}
function coalesce_(a, b) { return (b !== undefined && b !== null && String(b).trim() !== '') ? b : a; }

function effectiveFrom_(orig, ov){
  const eff = Object.assign({}, orig);
  let arrDate = coalesce_(orig['Arrival date'], ov['Override Arrival']);
  let arrTime = coalesce_(orig['Arrival time'], ov['Override Arrival Time']);
  let depDate = coalesce_(orig['Departure date'], ov['Override Departure']);
  let depTime = coalesce_(orig['Departure time'], ov['Override Departure Time']);
  const tz = Session.getScriptTimeZone();
  if (arrDate instanceof Date && (!arrTime || arrTime === '')) {
    arrTime = Utilities.formatDate(arrDate, tz, 'HH:mm');
  }
  if (depDate instanceof Date && (!depTime || depTime === '')) {
    depTime = Utilities.formatDate(depDate, tz, 'HH:mm');
  }
  eff['Arrival date'] = arrDate; eff['Arrival time'] = arrTime;
  eff['Departure date'] = depDate; eff['Departure time'] = depTime;

  eff['Spaces requested'] = coalesce_(orig['Spaces requested'], ov['Override Spaces']);
  eff['Total guests'] = coalesce_(orig['Total guests'], ov['Override Headcount']);
  eff['Accommodation (quantities)'] = coalesce_(orig['Accommodation (quantities)'], ov['Override Accommodation (quantities)']);
  eff['First meal included'] = coalesce_(orig['First meal included'], ov['Override First meal included']);
  eff['Last meal included']  = coalesce_(orig['Last meal included'],  ov['Override Last meal included']);
  eff['Catering selections (select all that apply)'] = coalesce_(orig['Catering selections (select all that apply)'], ov['Override Catering selections']);

  eff['_Approved'] = String(ov['Approved (Yes/No)']||'').toLowerCase().startsWith('y');
  eff['_Notes'] = ov['Notes (for customer)'] || '';
  return eff;
}

function diffAndLog_(bookingId, before, after, notes){
  const fields = [
    'Arrival date','Arrival time','Departure date','Departure time',
    'Spaces requested','Total guests','Accommodation (quantities)',
    'First meal included','Last meal included','Catering selections (select all that apply)'
  ];
  const sh = ensure_(SpreadsheetApp.getActive(), 'CHANGES_LOG',
    ["Timestamp","BookingID","Staff","Field","Old Value","New Value","Notes"]);
  const user = Session.getActiveUser().getEmail() || 'unknown';
  const rows = [];
  fields.forEach(f => {
    const oldV = String(before[f]||'');
    const newV = String(after[f]||'');
    if (oldV !== newV) rows.push([new Date(), bookingId, user, f, oldV, newV, notes||'']);
  });
  if (rows.length) sh.getRange(sh.getLastRow()+1, 1, rows.length, rows[0].length).setValues(rows);
}

// Reads overlapping bookings and ensures dorm-bed capacity isn't exceeded.
// Counts either "Dorm beds: N" or "Single B&B: N" in the Accommodation (quantities) text.
function checkDormBedCapacity_(ss, start, end, requestedBeds, capacity){
  const maxBeds = Number(capacity['Dorm_Beds'] || 0);
  if (!maxBeds || !requestedBeds) return [];

  const sh = ss.getSheetByName('BOOKINGS');
  const data = sh.getDataRange().getValues();
  if (data.length <= 1) return [];
  const h = data[0], rows = data.slice(1);

  const idx = (name) => h.indexOf(name);
  const strip = (d) => { const x = new Date(d); x.setHours(0,0,0,0); return x; };

  // Helper: extract beds from the "Accommodation (quantities)" string
  function extractBedsFromAccom_(txt){
    const s = String(txt || '');
    let m = s.match(/Dorm beds:\s*(\d+)/i);
    if (m) return Number(m[1]);
    m = s.match(/Single B&B:\s*(\d+)/i);
    if (m) return Number(m[1]);
    return 0;
  }

  // Build daily occupancy from existing bookings
  const occ = {}; // key = day (ms), value = beds in use
  rows.forEach(r => {
    const arrive = r[idx('Arrival')], depart = r[idx('Departure')];
    if (!arrive || !depart) return;
    const accom = r[idx('Accommodation (quantities)')] || '';
    const bedsInThisBooking = extractBedsFromAccom_(accom);
    if (!bedsInThisBooking) return;

    for (let d = strip(arrive); d <= strip(depart); d = new Date(d.valueOf() + 86400000)) {
      const k = d.valueOf();
      occ[k] = (occ[k] || 0) + bedsInThisBooking;
    }
  });

  // Check this booking's requested beds against each day in its range
  const issues = [];
  for (let d = strip(start); d <= strip(end); d = new Date(d.valueOf() + 86400000)) {
    const k = d.valueOf();
    const after = (occ[k] || 0) + requestedBeds;
    if (after > maxBeds) {
      issues.push(`Dorm beds exceed capacity on ${d.toDateString()} (${after}/${maxBeds}).`);
    }
  }
  return issues;
}

/** Apply Admin overrides to selected BOOKING row (rebuild meals, re-check, optional holds) */
function applyAdminChanges(){
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('BOOKINGS');
  const cell = sh.getActiveCell();
  if (!cell) { SpreadsheetApp.getUi().alert('Click a booking row first.'); return; }
  const header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const rowIndex = cell.getRow();
  if (rowIndex === 1) { SpreadsheetApp.getUi().alert('Select a booking row, not the header.'); return; }

  const row = sh.getRange(rowIndex, 1, 1, header.length).getValues()[0];
  const B = Object.fromEntries(header.map((k,i)=>[k,row[i]]));
  const bookingId = B['BookingID'];
  if (!bookingId) { SpreadsheetApp.getUi().alert('No BookingID on this row.'); return; }

  const tz = Session.getScriptTimeZone();
  const orig = {
    'Arrival date' : B['Arrival'],
    'Arrival time' : B['Arrival'] ? Utilities.formatDate(B['Arrival'], tz, 'HH:mm') : '',
    'Departure date': B['Departure'],
    'Departure time' : B['Departure'] ? Utilities.formatDate(B['Departure'], tz, 'HH:mm') : '',
    'Spaces requested': B['Spaces'],
    'Total guests': B['Headcount'],
    'Accommodation (quantities)': B['Accommodation (quantities)'],
    'First meal included': '', 'Last meal included': '',
    'Catering selections (select all that apply)': B['Catering']
  };

  const ov = readOverrides_(bookingId);
  const eff = effectiveFrom_(orig, ov);

  const cfg = readConfig_();
  const capacity = readKeyed_('CAPACITY');
  const resources = readKeyed_('RESOURCES');

  const parsed = parseDates_(eff, cfg);
  const headcount = calcHeadcount_(eff);

  // Rebuild MEALS for this booking
  const mealsSh = ss.getSheetByName('MEALS');
  if (mealsSh.getLastRow() > 1) {
    const all = mealsSh.getDataRange().getValues();
    const mh = all[0];
    const keep = [mh].concat(all.slice(1).filter(r => r[mh.indexOf('BookingID')] !== bookingId));
    mealsSh.clearContents();
    mealsSh.getRange(1,1,keep.length, keep[0].length).setValues(keep);
  }
  const meals = buildMeals_(parsed, eff, headcount, cfg);
  appendMeals_(ss, meals, eff, bookingId);

  // Re-check conflicts
  const issues = [];
  issues.push(...validateRules_(eff, parsed, headcount, capacity, cfg));
  issues.push(...checkCapacities_(eff, capacity));
  issues.push(...checkCalendars_(parsed.start, parsed.end, eff, resources));

  const status = issues.length ? 'Pending — Conflict' : 'Pending';

  // Update BOOKINGS row with effective values
  const updates = {
    'Arrival': parsed.start,
    'Departure': parsed.end,
    'Headcount': headcount,
    'Spaces': eff['Spaces requested'],
    'Catering': eff['Catering selections (select all that apply)'],
    'Status': status
  };
  Object.keys(updates).forEach(k=>{
    const c = header.indexOf(k)+1;
    if (c>0) sh.getRange(rowIndex, c).setValue(updates[k]);
  });

  // Add a note to Status cell
setStatusAndNote_(sh, header, rowIndex, status, issues);

// Refresh CONFLICTS entries for this booking
clearConflictsForBooking_(bookingId);
const org = B['Org/Name'] || '';
logConflicts_(bookingId, org, issues);

  // Log diffs
  diffAndLog_(bookingId, orig, eff, ov['Notes (for customer)']);

  // Optional: create/refresh calendar holds if Approved = Yes
  if (eff['_Approved']) {
    const org = B['Org/Name'] || '';
    try { holdResources_(parsed.start, parsed.end, eff, resources, bookingId, org); } catch(err) {}
  }

  // Email amendment summary to the customer & admin
  // try { sendAmendmentEmail_(B, orig, eff, issues); } catch(err) {}

  SpreadsheetApp.getUi().alert('Admin changes applied.');
}

function sendAmendmentEmail_(B, before, after, issues){
  const cfg = readConfig_();
  const to = [cfg.AdminEmail, B['Email']].filter(Boolean).join(',');
  const changes = [
    ['Arrival', before['Arrival date']+' '+(before['Arrival time']||''), after['Arrival date']+' '+(after['Arrival time']||'')],
    ['Departure', before['Departure date']+' '+(before['Departure time']||''), after['Departure date']+' '+(after['Departure time']||'')],
    ['Spaces', before['Spaces requested'], after['Spaces requested']],
    ['Headcount', before['Total guests'], after['Total guests']],
    ['First meal', before['First meal included'], after['First meal included']],
    ['Last meal', before['Last meal included'], after['Last meal included']],
  ].filter(([_,o,n]) => String(o||'') !== String(n||''))
   .map(([f,o,n]) => `<tr><td>${f}</td><td>${o||'-'}</td><td>${n||'-'}</td></tr>`).join('');

  const html = `
    <div style="font-family:Arial,sans-serif">
      <h2>Holy Cross Centre – Booking amended</h2>
      <p><b>Booking ID:</b> ${B['BookingID']} – ${B['Org/Name']||''}</p>
      ${issues.length ? `<p><b>Notes:</b><br>${issues.join('<br>')}</p>` : ''}
      <table border="1" cellpadding="6" cellspacing="0">
        <tr><th>Field</th><th>Previous</th><th>New</th></tr>${changes || '<tr><td colspan="3">Details updated.</td></tr>'}
      </table>
      ${B['EditLink'] ? `<p>If you wish, you may also review your answers here: <a href="${B['EditLink']}">Edit booking</a>.</p>` : ''}
    </div>`;
  MailApp.sendEmail({to, subject:`HCC Booking amended – ${B['Org/Name']||''}`, htmlBody: html});
}

/** ===================== HOLDS (create calendar events) ===================== **/
function holdResources_(start, end, r, res, bookingId, org){
  const RESOURCE_KEYS = ['Dorms','Chapel','Dining Hall','Chapter','Corbett','La Velle','Morris','Outdoor Picnic Space'];
  const selectedSet = new Set(toArray_(r['Spaces requested']));
  const wantsWhole = selectedSet.has('Whole Centre Day Hire');
  const title = `${bookingId} – ${org}`;
  const desc  = 'Created by HCC Bookings';

  let targets = wantsWhole ? RESOURCE_KEYS.slice()
                           : RESOURCE_KEYS.filter(n => selectedSet.has(n));
  if (res['Whole Centre']) targets.push('Whole Centre');

  targets.forEach(name => {
    const id = res[name], cal = id && CalendarApp.getCalendarById(id);
    if (cal) cal.createEvent(title, start, end, {description: desc});
  });
}

/** Menu helpers for selected booking **/
function menuGenInvoice(){
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('BOOKINGS');
  const cell = sh.getActiveCell();
  if (!cell) { SpreadsheetApp.getUi().alert('Click a booking row first.'); return; }
  const header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const row = sh.getRange(cell.getRow(), 1, 1, header.length).getValues()[0];
  const bookingId = row[header.indexOf('BookingID')];
  if (!bookingId) { SpreadsheetApp.getUi().alert('No BookingID on this row.'); return; }
  const invoiceId = generateInvoiceForBooking(bookingId);
  SpreadsheetApp.getUi().alert('Invoice generated: '+invoiceId);
}

function menuCreateHolds(){
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('BOOKINGS');
  const cell = sh.getActiveCell();
  if (!cell) { SpreadsheetApp.getUi().alert('Click a booking row first.'); return; }
  const header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const row = sh.getRange(cell.getRow(), 1, 1, header.length).getValues()[0];
  const B = Object.fromEntries(header.map((k,i)=>[k,row[i]]));
  const bookingId = B['BookingID'];
  if (!bookingId) { SpreadsheetApp.getUi().alert('No BookingID on this row.'); return; }

  const resources = readKeyed_('RESOURCES');
  const r = {
    'Spaces requested': B['Spaces']
  };
  holdResources_(B['Arrival'], B['Departure'], r, resources, bookingId, (B['Org/Name']||''));
  SpreadsheetApp.getUi().alert('Holds created on resource calendars.');
}
