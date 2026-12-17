/**
 * রক্তসেতু (RoktoSetu) — Backend: Google Apps Script (V8) + Google Spreadsheet
 * ==========================================================================
 * Deploy করার নিয়ম:
 *   1. একটি Google Spreadsheet খুলুন (নাম দিন যেমন "RoktoSetu DB")।
 *   2. Extensions → Apps Script → এই ফাইলের পুরো কোড paste করুন → Save।
 *   3. উপরের function তালিকা থেকে setup() বেছে Run করুন (প্রথমবার permission
 *      চাইলে Allow দিন)। এতে donors, requests, volunteers, reports tab তৈরি হবে।
 *      (setup না চালালেও প্রতিটি request-এ tab auto-create হয়।)
 *   4. Deploy → New deployment → Web app → Execute as: Me,
 *      Who has access: Anyone → Deploy। পাওয়া Web App URL-টি frontend-এ বসান।
 *   5. কোড বদলালে Deploy → Manage deployments → Edit → New version দিতে হবে।
 *
 * Admin (sheet থেকে):
 *   - donors tab-এ status কলামে hidden লিখলে দাতা তালিকা থেকে লুকিয়ে যাবে,
 *     active লিখলে ফিরে আসবে। paused কলামে TRUE দিলে সাময়িক বিরতি।
 *   - requests tab-এ status: active / fulfilled / hidden।
 *   - report_count ৩+ হলে status auto hidden হয়; যাচাই করে active করে ফেরত আনুন।
 *   - code কলামটি গোপন কোড — কারো সঙ্গে share করবেন না।
 */

// ---------- ধ্রুবক ----------
var GROUPS = ['A+', 'A-', 'B+', 'B-', 'AB+', 'AB-', 'O+', 'O-'];
var DISTRICTS = ['ঢাকা','গাজীপুর','নারায়ণগঞ্জ','টাঙ্গাইল','কিশোরগঞ্জ','মানিকগঞ্জ','মুন্সীগঞ্জ','নরসিংদী','ফরিদপুর','গোপালগঞ্জ','মাদারীপুর','রাজবাড়ী','শরীয়তপুর','ময়মনসিংহ','জামালপুর','নেত্রকোণা','শেরপুর','চট্টগ্রাম','কক্সবাজার','কুমিল্লা','ব্রাহ্মণবাড়িয়া','চাঁদপুর','ফেনী','খাগড়াছড়ি','লক্ষ্মীপুর','নোয়াখালী','রাঙামাটি','বান্দরবান','রাজশাহী','বগুড়া','জয়পুরহাট','নওগাঁ','নাটোর','চাঁপাইনবাবগঞ্জ','পাবনা','সিরাজগঞ্জ','খুলনা','বাগেরহাট','চুয়াডাঙ্গা','যশোর','ঝিনাইদহ','কুষ্টিয়া','মাগুরা','মেহেরপুর','নড়াইল','সাতক্ষীরা','বরিশাল','বরগুনা','ভোলা','ঝালকাঠি','পটুয়াখালী','পিরোজপুর','সিলেট','হবিগঞ্জ','মৌলভীবাজার','সুনামগঞ্জ','রংপুর','দিনাজপুর','গাইবান্ধা','কুড়িগ্রাম','লালমনিরহাট','নীলফামারী','পঞ্চগড়','ঠাকুরগাঁও'];
var URGENCIES = ['critical', 'urgent', 'normal'];
var GENDERS = ['male', 'female', 'na'];
var BAD_WORDS = ['fuck', 'shit', 'bitch', 'bastard', 'মাদারচোদ', 'খানকি', 'চোদা', 'বেশ্যা', 'হারামজাদা'];
var HEADERS = {
  donors: ['id','created_at','name','group','district','area','phone','whatsapp','gender','birth_year','weight','last_donation','never_donated','phone_public','paused','status','code','report_count'],
  requests: ['id','created_at','patient_name','hide_patient_name','problem','group','bags','hospital','district','area','needed_at','urgency','contact_name','phone','relation','note','status','code','report_count'],
  volunteers: ['id','created_at','name','district','phone','interest','camp_interest','note','status'],
  reports: ['id','created_at','type','target_id','reason']
};

// ---------- Sheet সাহায্যকারী ----------
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function ensureSheets() {
  var ss = ss_();
  Object.keys(HEADERS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) {
      try { sh = ss.insertSheet(name); }
      catch (e) { sh = ss.getSheetByName(name); } // সমান্তরাল request-এ তৈরি হয়ে গেলে
    }
    if (sh && sh.getLastRow() === 0) sh.appendRow(HEADERS[name]);
  });
}

function setup() { ensureSheets(); Logger.log('RoktoSetu setup সম্পন্ন: donors, requests, volunteers, reports'); }

/** Sheet-এর সব row object আকারে; _row = sheet-এর ১-ভিত্তিক row নম্বর */
function readRows_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) return [];
  var values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  var head = values[0].map(function (h) { return String(h).trim(); });
  var out = [];
  for (var r = 1; r < values.length; r++) {
    if (values[r].join('') === '') continue;
    var obj = { _row: r + 1 };
    head.forEach(function (h, c) { if (h) obj[h] = values[r][c]; });
    out.push(obj);
  }
  return out;
}

function appendObj_(name, obj) {
  var sh = ss_().getSheetByName(name);
  sh.appendRow(HEADERS[name].map(function (h) {
    return obj[h] === undefined || obj[h] === null ? '' : obj[h];
  }));
  // মোবাইল নম্বর যেন সংখ্যা হয়ে শুরুর 0 হারিয়ে না ফেলে — text হিসেবে আবার বসানো
  var row = sh.getLastRow();
  ['phone', 'whatsapp'].forEach(function (h) {
    var c = HEADERS[name].indexOf(h);
    if (c >= 0 && obj[h]) sh.getRange(row, c + 1).setNumberFormat('@').setValue(String(obj[h]));
  });
}

function setCell_(name, row, col, value) {
  var c = HEADERS[name].indexOf(col);
  if (c >= 0) ss_().getSheetByName(name).getRange(row, c + 1).setValue(value);
}

// ---------- সাধারণ সাহায্যকারী ----------
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function fail_(msg) { return { ok: false, error: msg }; }

function clean_(v, max) {
  if (v === undefined || v === null) return '';
  return String(v).replace(/<[^>]*>/g, ' ').replace(/^[=+\-@]+/, '')
    .replace(/\s+/g, ' ').trim().slice(0, max || 500);
}
function hasBadWord_(s) {
  var low = String(s || '').toLowerCase();
  return BAD_WORDS.some(function (w) { return low.indexOf(w) !== -1; });
}
function truthy_(v) { return v === true || v === 1 || /^(true|yes|হ্যাঁ)$/i.test(String(v || '').trim()); }

function normalizePhone_(v) {
  var p = String(v || '').replace(/[\s\-()]/g, '');
  if (p.indexOf('+880') === 0) p = '0' + p.slice(4);
  else if (p.indexOf('880') === 0 && p.length === 13) p = '0' + p.slice(3);
  return /^01[3-9]\d{8}$/.test(p) ? p : null;
}

function parseDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return isNaN(v) ? null : v;
  var s = String(v).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  var d = m ? new Date(+m[1], +m[2] - 1, +m[3]) : new Date(s);
  return isNaN(d) ? null : d;
}
function iso_(v) { var d = parseDate_(v); return d ? d.toISOString() : null; }

function makeId_() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
}
function makeCode_() {
  var chars = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // বিভ্রান্তিকর 0/O/1/I/L বাদ
  var c = '';
  for (var i = 0; i < 6; i++) c += chars.charAt(Math.floor(Math.random() * chars.length));
  return c;
}

/** নাম/লেখা যাচাই: দৈর্ঘ্য + খারাপ শব্দ; সমস্যা থাকলে error বার্তা, নইলে null */
function checkText_(label, value, min, max) {
  if (value.length < min) return label + ' ঠিকমতো লিখুন।';
  if (value.length > max) return label + ' বেশি লম্বা হয়ে গেছে।';
  if (hasBadWord_(value)) return 'অশালীন শব্দ ব্যবহার করা যাবে না।';
  return null;
}
function checkGroupDistrict_(group, district) {
  if (GROUPS.indexOf(group) === -1) return 'সঠিক রক্তের গ্রুপ বেছে নিন।';
  if (DISTRICTS.indexOf(district) === -1) return 'সঠিক জেলা বেছে নিন।';
  return null;
}

// ---------- Eligibility / মেয়াদ ----------
function donorEligibility_(d, now) {
  if (truthy_(d.never_donated) || !d.last_donation) return { available: true, daysUntilAvailable: 0 };
  var last = parseDate_(d.last_donation);
  if (!last) return { available: true, daysUntilAvailable: 0 };
  var need = String(d.gender) === 'male' ? 90 : 120; // পুরুষ ৯০ দিন, নারী/অন্যান্য ১২০ দিন
  var passed = Math.floor((now - last) / 86400000);
  return { available: passed >= need, daysUntilAvailable: Math.max(0, need - passed) };
}
function requestExpired_(r, now) {
  var needed = parseDate_(r.needed_at), created = parseDate_(r.created_at);
  if (needed && now - needed > 2 * 86400000) return true;   // প্রয়োজনীয় তারিখের ২ দিন পর
  if (created && now - created > 7 * 86400000) return true; // তৈরির ৭ দিন পর
  return false;
}

// ---------- GET ----------
function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (p.action === 'ping') return json_({ ok: true, pong: true, time: new Date().toISOString() });
    ensureSheets();
    if (p.action === 'stats') return json_({ ok: true, stats: getStats_() });
    if (p.action === 'donors') return json_({ ok: true, donors: getDonors_(p) });
    if (p.action === 'requests') return json_({ ok: true, requests: getRequests_(p) });
    return json_(fail_('অজানা অনুরোধ।'));
  } catch (err) {
    return json_(fail_('সার্ভারে সমস্যা হয়েছে, আবার চেষ্টা করুন।'));
  }
}

function getStats_() {
  var now = new Date();
  var donors = readRows_('donors').filter(function (d) { return d.status === 'active'; });
  var requests = readRows_('requests');
  var districts = {};
  donors.forEach(function (d) { if (d.district) districts[d.district] = true; });
  return {
    totalDonors: donors.length,
    availableDonors: donors.filter(function (d) {
      return !truthy_(d.paused) && donorEligibility_(d, now).available;
    }).length,
    activeRequests: requests.filter(function (r) {
      return r.status === 'active' && !requestExpired_(r, now);
    }).length,
    fulfilledRequests: requests.filter(function (r) { return r.status === 'fulfilled'; }).length,
    districtsCovered: Object.keys(districts).length
  };
}

function getDonors_(p) {
  var now = new Date();
  return readRows_('donors')
    .filter(function (d) { return d.status === 'active' && !truthy_(d.paused); })
    .filter(function (d) { return !p.group || d.group === p.group; })
    .filter(function (d) { return !p.district || d.district === p.district; })
    .filter(function (d) {
      return !p.area || String(d.area || '').toLowerCase().indexOf(String(p.area).toLowerCase()) !== -1;
    })
    .map(function (d) {
      var el = donorEligibility_(d, now);
      var pub = truthy_(d.phone_public);
      return {
        id: String(d.id), name: String(d.name || ''), group: String(d.group || ''),
        district: String(d.district || ''), area: String(d.area || ''),
        available: el.available, daysUntilAvailable: el.daysUntilAvailable,
        lastDonation: iso_(d.last_donation),
        // privacy: phone_public false হলে নম্বর কখনো পাঠানো হয় না
        phone: pub ? (String(d.phone || '') || null) : null,
        whatsapp: pub ? (String(d.whatsapp || '') || null) : null,
        phonePublic: pub
      };
    })
    .sort(function (a, b) {
      if (a.available !== b.available) return a.available ? -1 : 1;
      return a.daysUntilAvailable - b.daysUntilAvailable;
    });
}

function getRequests_(p) {
  var now = new Date();
  var rank = { critical: 0, urgent: 1, normal: 2 };
  return readRows_('requests')
    .filter(function (r) { return r.status === 'active' && !requestExpired_(r, now); })
    .filter(function (r) { return !p.group || r.group === p.group; })
    .filter(function (r) { return !p.district || r.district === p.district; })
    .sort(function (a, b) {
      var d = (rank[a.urgency] !== undefined ? rank[a.urgency] : 2) -
              (rank[b.urgency] !== undefined ? rank[b.urgency] : 2);
      if (d) return d;
      return (parseDate_(b.created_at) || 0) - (parseDate_(a.created_at) || 0); // নতুন আগে
    })
    .map(function (r) {
      return {
        id: String(r.id),
        patientName: truthy_(r.hide_patient_name) ? null : (String(r.patient_name || '') || null),
        problem: String(r.problem || ''), group: String(r.group || ''),
        bags: Number(r.bags) || 0, hospital: String(r.hospital || ''),
        district: String(r.district || ''), area: String(r.area || ''),
        neededAt: iso_(r.needed_at), urgency: String(r.urgency || 'normal'),
        contactName: String(r.contact_name || ''), phone: String(r.phone || ''),
        whatsapp: String(r.phone || '') || null, relation: String(r.relation || ''),
        note: String(r.note || ''), createdAt: iso_(r.created_at), status: String(r.status || '')
      };
    });
}

// ---------- POST ----------
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    ensureSheets();
    var body;
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
    catch (err) { return json_(fail_('ভুল তথ্য পাঠানো হয়েছে।')); }
    var handlers = {
      registerDonor: registerDonor_, createRequest: createRequest_,
      fulfillRequest: fulfillRequest_, report: report_,
      joinVolunteer: joinVolunteer_, updateDonorAvailability: updateDonorAvailability_
    };
    if (!handlers[body.action]) return json_(fail_('অজানা অনুরোধ।'));
    return json_(handlers[body.action](body));
  } catch (err) {
    return json_(fail_('সার্ভারে সমস্যা হয়েছে, আবার চেষ্টা করুন।'));
  } finally {
    lock.releaseLock();
  }
}

function registerDonor_(b) {
  var name = clean_(b.name, 60), area = clean_(b.area, 80);
  var err = checkText_('নাম', name, 2, 60) || checkText_('এলাকা', area, 0, 80) ||
            checkGroupDistrict_(b.group, b.district);
  if (err) return fail_(err);
  if (!truthy_(b.consent)) return fail_('সম্মতি দেওয়া বাধ্যতামূলক।');
  var phone = normalizePhone_(b.phone);
  if (!phone) return fail_('সঠিক মোবাইল নম্বর দিন (01 দিয়ে শুরু, ১১ সংখ্যা)।');
  var whatsapp = '';
  if (truthy_(b.whatsappSame)) whatsapp = phone;
  else if (b.whatsapp) {
    whatsapp = normalizePhone_(b.whatsapp);
    if (!whatsapp) return fail_('সঠিক WhatsApp নম্বর দিন।');
  }
  var gender = GENDERS.indexOf(b.gender) !== -1 ? b.gender : 'na';
  var birthYear = b.birthYear ? parseInt(b.birthYear, 10) : '';
  if (birthYear !== '') {
    if (isNaN(birthYear)) return fail_('জন্ম সাল ঠিকমতো দিন।');
    var age = new Date().getFullYear() - birthYear;
    if (age < 18) return fail_('রক্তদাতার বয়স অন্তত ১৮ হতে হবে');
    if (age > 70) return fail_('রক্তদাতার বয়স ৭০-এর বেশি হলে নিবন্ধন করা যাবে না।');
  }
  var weight = b.weight ? Number(b.weight) : '';
  if (weight !== '' && (isNaN(weight) || weight < 25 || weight > 250)) return fail_('ওজন ঠিকমতো দিন।');
  var never = truthy_(b.neverDonated);
  var last = never ? null : parseDate_(b.lastDonation);
  if (!never && b.lastDonation && !last) return fail_('শেষ রক্তদানের তারিখ ঠিকমতো দিন।');
  if (last && last > new Date()) return fail_('শেষ রক্তদানের তারিখ ভবিষ্যতের হতে পারে না।');

  var duplicate = readRows_('donors').some(function (d) {
    return d.status === 'active' && String(d.phone) === phone && d.group === b.group;
  });
  if (duplicate) return fail_('এই নম্বর ও গ্রুপে আপনি আগেই নিবন্ধিত। তথ্য আপডেট করতে আপনার গোপন কোড ব্যবহার করুন।');

  var id = makeId_(), code = makeCode_();
  appendObj_('donors', {
    id: id, created_at: new Date().toISOString(), name: name, group: b.group,
    district: b.district, area: area, phone: phone, whatsapp: whatsapp, gender: gender,
    birth_year: birthYear, weight: weight, last_donation: last ? last.toISOString() : '',
    never_donated: never, phone_public: truthy_(b.phonePublic), paused: false,
    status: 'active', code: code, report_count: 0
  });
  return { ok: true, id: id, code: code };
}

function createRequest_(b) {
  var patientName = clean_(b.patientName, 60), problem = clean_(b.problem, 500),
      hospital = clean_(b.hospital, 120), area = clean_(b.area, 80),
      contactName = clean_(b.contactName, 60), relation = clean_(b.relation, 60),
      note = clean_(b.note, 500);
  var err = checkText_('রোগীর নাম', patientName, 0, 60) || checkText_('সমস্যা', problem, 2, 500) ||
            checkText_('হাসপাতাল', hospital, 2, 120) || checkText_('এলাকা', area, 0, 80) ||
            checkText_('যোগাযোগের নাম', contactName, 2, 60) || checkText_('সম্পর্ক', relation, 0, 60) ||
            checkText_('নোট', note, 0, 500) || checkGroupDistrict_(b.group, b.district);
  if (err) return fail_(err);
  if (!truthy_(b.consent)) return fail_('সম্মতি দেওয়া বাধ্যতামূলক।');
  var bags = parseInt(b.bags, 10);
  if (isNaN(bags) || bags < 1 || bags > 20) return fail_('ব্যাগের সংখ্যা ১ থেকে ২০-এর মধ্যে হতে হবে।');
  var urgency = b.urgency || 'normal';
  if (URGENCIES.indexOf(urgency) === -1) return fail_('সঠিক জরুরিতা বেছে নিন।');
  var phone = normalizePhone_(b.phone);
  if (!phone) return fail_('সঠিক মোবাইল নম্বর দিন (01 দিয়ে শুরু, ১১ সংখ্যা)।');
  var needed = parseDate_(b.neededAt);
  if (!needed) return fail_('কবে রক্ত লাগবে সেই তারিখ ঠিকমতো দিন।');

  var hourAgo = Date.now() - 3600000;
  var recent = readRows_('requests').filter(function (r) {
    var c = parseDate_(r.created_at);
    return String(r.phone) === phone && c && c.getTime() > hourAgo;
  }).length;
  if (recent >= 3) return fail_('এক ঘণ্টায় সর্বোচ্চ ৩টি অনুরোধ করা যাবে। কিছুক্ষণ পরে আবার চেষ্টা করুন।');

  var id = makeId_(), code = makeCode_();
  appendObj_('requests', {
    id: id, created_at: new Date().toISOString(), patient_name: patientName,
    hide_patient_name: truthy_(b.hidePatientName), problem: problem, group: b.group,
    bags: bags, hospital: hospital, district: b.district, area: area,
    needed_at: needed.toISOString(), urgency: urgency, contact_name: contactName,
    phone: phone, relation: relation, note: note, status: 'active', code: code, report_count: 0
  });
  return { ok: true, id: id, code: code };
}

function findById_(name, id) {
  var rows = readRows_(name);
  for (var i = 0; i < rows.length; i++) if (String(rows[i].id) === String(id)) return rows[i];
  return null;
}
function codeMatches_(row, code) {
  return row && String(row.code || '').trim().toUpperCase() === String(code || '').trim().toUpperCase() && !!code;
}

function fulfillRequest_(b) {
  var r = findById_('requests', b.id);
  if (!r) return fail_('অনুরোধটি পাওয়া যায়নি।');
  if (!codeMatches_(r, b.code)) return fail_('গোপন কোড মিলছে না।');
  if (r.status !== 'fulfilled') setCell_('requests', r._row, 'status', 'fulfilled');
  return { ok: true };
}

function updateDonorAvailability_(b) {
  var d = findById_('donors', b.id);
  if (!d) return fail_('দাতার তথ্য পাওয়া যায়নি।');
  if (!codeMatches_(d, b.code)) return fail_('গোপন কোড মিলছে না।');
  if (b.lastDonation !== undefined && b.lastDonation !== null && b.lastDonation !== '') {
    var last = parseDate_(b.lastDonation);
    if (!last) return fail_('শেষ রক্তদানের তারিখ ঠিকমতো দিন।');
    if (last > new Date()) return fail_('শেষ রক্তদানের তারিখ ভবিষ্যতের হতে পারে না।');
    setCell_('donors', d._row, 'last_donation', last.toISOString());
    setCell_('donors', d._row, 'never_donated', false);
  }
  if (b.paused !== undefined && b.paused !== null) {
    setCell_('donors', d._row, 'paused', truthy_(b.paused));
  }
  return { ok: true };
}

function report_(b) {
  if (b.type !== 'request' && b.type !== 'donor') return fail_('ভুল রিপোর্টের ধরন।');
  var reason = clean_(b.reason, 500);
  var tab = b.type === 'request' ? 'requests' : 'donors';
  var target = findById_(tab, b.id);
  if (!target) return fail_('যেটি রিপোর্ট করছেন তা পাওয়া যায়নি।');
  appendObj_('reports', {
    id: makeId_(), created_at: new Date().toISOString(),
    type: b.type, target_id: String(b.id), reason: reason
  });
  var count = (Number(target.report_count) || 0) + 1;
  setCell_(tab, target._row, 'report_count', count);
  if (count >= 3) setCell_(tab, target._row, 'status', 'hidden'); // admin active করে ফেরত আনতে পারবেন
  return { ok: true };
}

function joinVolunteer_(b) {
  var name = clean_(b.name, 60), interest = clean_(b.interest, 200), note = clean_(b.note, 500);
  var err = checkText_('নাম', name, 2, 60) || checkText_('আগ্রহ', interest, 0, 200) ||
            checkText_('নোট', note, 0, 500);
  if (err) return fail_(err);
  if (DISTRICTS.indexOf(b.district) === -1) return fail_('সঠিক জেলা বেছে নিন।');
  var phone = normalizePhone_(b.phone);
  if (!phone) return fail_('সঠিক মোবাইল নম্বর দিন (01 দিয়ে শুরু, ১১ সংখ্যা)।');
  var id = makeId_();
  appendObj_('volunteers', {
    id: id, created_at: new Date().toISOString(), name: name, district: b.district,
    phone: phone, interest: interest, camp_interest: truthy_(b.campInterest),
    note: note, status: 'active'
  });
  return { ok: true, id: id };
}
