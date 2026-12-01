/**
 * ATEN website backend — Google Apps Script
 * ------------------------------------------------------------
 * Replaces the old Express + Supabase backend.
 *  - Google Sheet tabs = your old database tables (same column names)
 *  - Google Drive folder = your old storage bucket
 *  - Firebase login tokens are checked on every write
 *
 * Setup (once):  run setup()  from the editor, then Deploy → Web app.
 * Script Properties (optional): LEAD_EMAIL, DEPLOY_HOOK_URL
 */

// ---------- Table definitions (mirror the old database) ----------
const TABLES = {
  users: ['id', 'uid', 'name', 'phone', 'email', 'created_at', 'last_seen'],
  admin: ['id', 'name', 'email', 'phone', 'created_at'],
  projects: [
    'id', 'slug', 'title', 'location_area', 'city', 'address', 'rera', 'status', 'property_type',
    'configurations', 'blocks', 'units', 'floors', 'land_area', 'description', 'videos',
    'developer_name', 'developer_logo', 'developer_description', 'highlights', 'amenities',
    'gallery', 'thumbnail', 'brochure_url', 'other_documents', 'contact_phone', 'contact_email',
    'price_info', 'handover', 'published', 'created_at', 'updated_at',
  ],
  home_enquiries: ['id', 'user_id', 'name', 'phone', 'email', 'city', 'type', 'bathroom_number',
    'kitchen_type', 'material', 'area', 'theme', 'status', 'notes', 'created_at'],
  custom_enquiries: ['id', 'user_id', 'name', 'phone', 'email', 'type', 'city', 'area', 'message',
    'status', 'notes', 'created_at'],
  kb_enquiries: ['id', 'user_id', 'name', 'phone', 'type', 'email', 'city', 'area', 'bathroom_type',
    'kitchen_type', 'kitchen_theme', 'status', 'notes', 'created_at'],
  wardrobe_enquiries: ['id', 'user_id', 'name', 'phone', 'type', 'email', 'city', 'length',
    'wardrobe_type', 'material', 'finish', 'status', 'notes', 'created_at'],
  project_leads: ['id', 'user_id', 'name', 'phone', 'project_slug', 'project_title', 'action',
    'status', 'notes', 'created_at'],
  engineering_enquiries: ['id', 'user_id', 'name', 'phone', 'email', 'city', 'location', 'plot_size',
    'built_up_area', 'floors', 'building_use', 'start_date', 'message', 'attachments', 'status', 'notes', 'created_at'],
  engineering_projects: ['id', 'title', 'type', 'location', 'scope', 'image', 'sort_order', 'published', 'created_at'],
  testimonials: ['id', 'name', 'customer_phone', 'review', 'service_type', 'isHome', 'page',
    'customer_type', 'rating', 'customer_image', 'created_at'],
  // Private per-project data (rate-card numbers, plan and cost-sheet links).
  // Never part of the public catalog; only returned by project.unlock after an enquiry.
  project_private: ['id', 'project_slug', 'key', 'value', 'created_at'],
};

// Columns stored as JSON text (arrays/objects), same as the old DB
const JSON_COLUMNS = ['configurations', 'videos', 'highlights', 'amenities', 'gallery',
  'other_documents', 'price_info'];

// Enquiry tables a logged-in user may write to, and the fields they may set
const ENQUIRY_FIELDS = {
  home_enquiries: ['email', 'city', 'type', 'bathroom_number', 'kitchen_type', 'material', 'area', 'theme'],
  custom_enquiries: ['email', 'type', 'city', 'area', 'message'],
  kb_enquiries: ['type', 'email', 'city', 'area', 'bathroom_type', 'kitchen_type', 'kitchen_theme'],
  wardrobe_enquiries: ['type', 'email', 'city', 'length', 'wardrobe_type', 'material', 'finish'],
  project_leads: ['project_slug', 'project_title', 'action'],
  engineering_enquiries: ['email', 'city', 'location', 'plot_size', 'built_up_area', 'floors', 'building_use',
    'start_date', 'message', 'attachments'],
};

const PROJECT_FIELDS = TABLES.projects.filter(c => !['id', 'created_at', 'updated_at'].includes(c));
const TESTIMONIAL_FIELDS = ['name', 'review', 'service_type', 'page', 'customer_type', 'rating', 'customer_image'];
const UPLOAD_FOLDERS = ['projects', 'developers', 'testimonials', 'engineering', 'enquiries', 'misc'];
const ENG_FIELDS = ['title', 'type', 'location', 'scope', 'image', 'sort_order', 'published'];
const MAX_UPLOAD_BYTES = 25 * 1024 * 1024;

// =================================================================
//  SETUP
// =================================================================
function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss;
  const existingId = props.getProperty('SHEET_ID');
  if (existingId) {
    ss = SpreadsheetApp.openById(existingId);
  } else {
    ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('ATEN Website Data');
    props.setProperty('SHEET_ID', ss.getId());
  }

  Object.keys(TABLES).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = TABLES[name];
    const current = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
    // add any missing columns at the end (never deletes your data)
    headers.forEach(h => {
      if (current.indexOf(h) === -1) {
        current.push(h);
        sh.getRange(1, current.length).setValue(h);
      }
    });
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, current.length).setFontWeight('bold').setBackground('#f3f3f3');
    // phone & id columns as plain text so Sheets doesn't mangle +91 numbers
    ['phone', 'customer_phone', 'contact_phone', 'uid'].forEach(col => {
      const idx = current.indexOf(col);
      if (idx > -1) sh.getRange(2, idx + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@');
    });
  });
  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);

  // Drive folders
  let rootId = props.getProperty('DRIVE_ROOT_ID');
  if (!rootId) {
    const root = DriveApp.createFolder('ATEN Website Files');
    rootId = root.getId();
    props.setProperty('DRIVE_ROOT_ID', rootId);
  }
  const root = DriveApp.getFolderById(rootId);
  UPLOAD_FOLDERS.forEach(name => getOrCreateFolder_(root, name));

  sessionSecret_(); // creates the secret used to sign login sessions
  Logger.log('📧 Login emails left today: ' + MailApp.getRemainingDailyQuota());
  Logger.log('✅ Setup done. Sheet: ' + ss.getUrl());
  Logger.log('✅ Drive folder: ' + root.getUrl());
}

/** Edit EMAIL below, then Run once to make yourself the first admin */
function addFirstAdmin() {
  const EMAIL = 'you@example.com'; // ← the email you will log in with
  const NAME = 'Owner';
  insertRow_('admin', { name: NAME, email: normalizeEmail_(EMAIL) });
  Logger.log('Admin added: ' + EMAIL);
}

// =================================================================
//  HTTP ENTRY POINTS
// =================================================================
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'catalog';
    if (action === 'catalog') return json_(getCatalog_());
    if (action === 'ping') return json_({ ok: true, time: new Date().toISOString() });
    return json_({ error: 'Unknown action' }, 400);
  } catch (err) {
    return json_({ error: String(err.message || err) }, 500);
  }
}

/**
 * All writes come here as POST with a text/plain JSON body:
 *   { action: "enquiry.create", token: "<firebase id token>", data: {...} }
 * (text/plain avoids the CORS preflight that Apps Script can't answer)
 */
function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents || '{}');
  } catch (err) {
    return json_({ error: 'Invalid JSON' }, 400);
  }
  const action = body.action;
  const data = body.data || {};
  try {
    const handler = ROUTES[action];
    if (!handler) return json_({ error: 'Unknown action: ' + action }, 400);
    const ctx = { token: body.token };
    const result = handler(data, ctx);
    return json_(result);
  } catch (err) {
    const status = err.status || 500;
    if (status === 500) console.error(action, err && err.stack);
    return json_({ error: String(err.message || err), status: status });
  }
}

const ROUTES = {
  // ---- auth ----
  'verify.send': (d) => verifySend_(d),
  'verify.check': (d) => verifyCheck_(d),
  'auth.sendOtp': (d) => sendOtp_(d),
  'auth.verifyOtp': (d) => verifyOtp_(d),
  'auth.sync': (d, ctx) => authSync_(d, ctx),

  // ---- public-ish (logged in users) ----
  'enquiry.create': (d, ctx) => createEnquiry_(d, ctx),
  'testimonial.mine': (d, ctx) => myTestimonials_(ctx),
  'testimonial.save': (d, ctx) => saveTestimonial_(d, ctx),
  'testimonial.delete': (d, ctx) => deleteTestimonial_(d, ctx),
  'upload': (d, ctx) => upload_(d, ctx),
  'project.unlock': (d, ctx) => unlockProject_(d, ctx),
  'project.enquire': (d) => enquireProject_(d),

  // ---- admin ----
  'admin.projects.list': (d, ctx) => { requireAdmin_(ctx); return { items: readAll_('projects').map(parseProject_) }; },
  'admin.projects.save': (d, ctx) => { requireAdmin_(ctx); return saveProject_(d); },
  'admin.projects.delete': (d, ctx) => { requireAdmin_(ctx); deleteRow_('projects', d.id); bustCatalog_(); return { ok: true }; },
  'admin.projects.import': (d, ctx) => { requireAdmin_(ctx); return importProjects_(d); },

  'admin.overview': (d, ctx) => { requireAdmin_(ctx); return adminOverview_(); },
  'admin.enquiries.list': (d, ctx) => { requireAdmin_(ctx); return listEnquiries_(d); },
  'admin.enquiries.all': (d, ctx) => { requireAdmin_(ctx); return allEnquiries_(); },
  'admin.enquiries.update': (d, ctx) => { requireAdmin_(ctx); return updateEnquiry_(d); },
  'admin.enquiries.delete': (d, ctx) => { requireAdmin_(ctx); checkTable_(d.table); deleteRow_(d.table, d.id); return { ok: true }; },

  'admin.testimonials.list': (d, ctx) => { requireAdmin_(ctx); return { items: readAll_('testimonials') }; },
  'admin.testimonials.update': (d, ctx) => { requireAdmin_(ctx); return adminUpdateTestimonial_(d); },
  'admin.testimonials.delete': (d, ctx) => { requireAdmin_(ctx); deleteRow_('testimonials', d.id); bustCatalog_(); return { ok: true }; },

  'admin.uploads.list': (d, ctx) => { requireAdmin_(ctx); return listUploads_(d); },
  'admin.uploads.delete': (d, ctx) => { requireAdmin_(ctx); return deleteUpload_(d); },
  'admin.uploads.rename': (d, ctx) => { requireAdmin_(ctx); return renameUpload_(d); },
  'admin.uploads.fromUrl': (d, ctx) => { requireAdmin_(ctx); return uploadFromUrl_(d); },

  'admin.admins.list': (d, ctx) => { requireAdmin_(ctx); return { items: readAll_('admin') }; },
  'admin.admins.add': (d, ctx) => { requireAdmin_(ctx); return addAdmin_(d); },
  'admin.admins.remove': (d, ctx) => { requireAdmin_(ctx); return removeAdmin_(d); },

  'admin.engineering.list': (d, ctx) => { requireAdmin_(ctx); return { items: readAll_('engineering_projects') }; },
  'admin.engineering.save': (d, ctx) => { requireAdmin_(ctx); return saveEngineering_(d); },
  'admin.engineering.delete': (d, ctx) => { requireAdmin_(ctx); deleteRow_('engineering_projects', d.id); bustCatalog_(); return { ok: true }; },

  'admin.publish': (d, ctx) => { requireAdmin_(ctx); return triggerDeploy_(); },
};

// =================================================================
//  AUTH — email OTP with signed session tokens
//  (Firebase tokens are still accepted, so mobile OTP can be switched
//   back on later without changing anything else)
// =================================================================
const OTP_TTL_SEC = 600;          // OTP valid for 10 minutes
const OTP_MAX_ATTEMPTS = 5;
const SESSION_DAYS = 180;         // stay logged in for ~6 months

function sessionSecret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('SESSION_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('SESSION_SECRET', s);
  }
  return s;
}

function b64url_(bytesOrString) {
  return Utilities.base64EncodeWebSafe(bytesOrString).replace(/=+$/, '');
}

function signSession_(user) {
  const payload = b64url_(JSON.stringify({ u: user.id, e: user.email, x: Date.now() + SESSION_DAYS * 864e5 }));
  const sig = b64url_(Utilities.computeHmacSha256Signature(payload, sessionSecret_()));
  return 's1.' + payload + '.' + sig;
}

function readSession_(token) {
  const parts = String(token).split('.');
  if (parts.length !== 3) throw httpError_('Session expired. Please log in again.', 401);
  const expected = b64url_(Utilities.computeHmacSha256Signature(parts[1], sessionSecret_()));
  if (expected !== parts[2]) throw httpError_('Session expired. Please log in again.', 401);
  const data = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[1])).getDataAsString());
  if (!data.x || data.x < Date.now()) throw httpError_('Session expired. Please log in again.', 401);
  return data;
}

/**
 * Returns who is calling:
 * { kind, uid, userId, email, emailVerified, phone, phoneVerified, name }
 */
function verifyToken_(token) {
  if (!token) throw httpError_('Please log in first', 401);
  if (String(token).indexOf('s1.') === 0) {
    const s = readSession_(token);
    const user = findBy_('users', 'id', s.u);
    if (!user) throw httpError_('Account not found. Please sign up again.', 401);
    return {
      kind: 'session', uid: user.uid, userId: user.id, name: user.name,
      email: normalizeEmail_(user.email), emailVerified: true,
      phone: user.phone || null, phoneVerified: false,
    };
  }
  return verifyFirebaseToken_(token);
}

/** Firebase ID token (kept for a future switch back to mobile OTP) */
function verifyFirebaseToken_(token) {
  const cache = CacheService.getScriptCache();
  const key = 'tok_' + sha256_(token);
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);

  const apiKey = PropertiesService.getScriptProperties().getProperty('FIREBASE_API_KEY');
  if (!apiKey) throw httpError_('Session expired. Please log in again.', 401);
  const res = UrlFetchApp.fetch(
    'https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + encodeURIComponent(apiKey),
    { method: 'post', contentType: 'application/json', payload: JSON.stringify({ idToken: token }), muteHttpExceptions: true }
  );
  if (res.getResponseCode() !== 200) throw httpError_('Session expired. Please log in again.', 401);
  const u = (JSON.parse(res.getContentText()).users || [])[0];
  if (!u) throw httpError_('Session expired. Please log in again.', 401);
  const user = findBy_('users', 'uid', u.localId);
  const info = {
    kind: 'firebase', uid: u.localId, userId: user ? user.id : null, name: u.displayName || null,
    email: normalizeEmail_(u.email), emailVerified: !!u.emailVerified,
    phone: u.phoneNumber || null, phoneVerified: !!u.phoneNumber,
  };
  cache.put(key, JSON.stringify(info), 300);
  return info;
}

function requireUser_(ctx) {
  const who = verifyToken_(ctx.token);
  const user = who.userId ? findBy_('users', 'id', who.userId) : null;
  if (!user) throw httpError_('Account not found. Please log in again.', 401);
  return { fb: who, user: user };
}

/** Admins are matched by verified email (or by verified mobile when Firebase phone login is used) */
function isAdmin_(who) {
  if (!who) return false;
  const admins = readAll_('admin');
  const email = who.emailVerified ? normalizeEmail_(who.email) : '';
  const phone = who.phoneVerified ? normalizePhone_(who.phone) : '';
  return admins.some(a =>
    (email && normalizeEmail_(a.email) === email) ||
    (phone && a.phone && normalizePhone_(a.phone) === phone));
}

function requireAdmin_(ctx) {
  const who = verifyToken_(ctx.token);
  if (!isAdmin_(who)) throw httpError_('Admin only', 403);
  return who;
}

function publicUser_(user, who) {
  return { id: user.id, name: user.name, phone: user.phone, email: user.email, isAdmin: isAdmin_(who) };
}

/**
 * Step 1 of login/sign-up: email a 6-digit code.
 * data: { email, intent: 'signup'|'signin', name?, phone? }
 */
function sendOtp_(d) {
  const email = normalizeEmail_(d.email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw httpError_('Enter a valid email address', 400);
  const intent = d.intent === 'signup' ? 'signup' : 'signin';
  const existing = findBy_('users', 'email', email) || findByNormalized_('users', 'email', email, normalizeEmail_);

  if (intent === 'signin' && !existing) throw httpError_('No account with this email. Please sign up first.', 404);
  if (intent === 'signup') {
    if (existing) throw httpError_('An account with this email already exists. Please sign in.', 409);
    if (!clean_(d.name)) throw httpError_('Please enter your name', 400);
    const phone = normalizePhone_(d.phone);
    if (!/^\+91\d{10}$/.test(phone)) throw httpError_('Enter a valid 10-digit mobile number', 400);
    if (findByNormalized_('users', 'phone', phone, normalizePhone_)) {
      throw httpError_('This mobile number is already registered. Please sign in with your email.', 409);
    }
  }

  const cache = CacheService.getScriptCache();
  const key = 'otp_' + sha256_(email);
  const prev = JSON.parse(cache.get(key) || 'null');
  if (prev && Date.now() - prev.sentAt < 60000) throw httpError_('Please wait a minute before requesting another code.', 429);
  const hourKey = 'otph_' + sha256_(email);
  const sentThisHour = Number(cache.get(hourKey) || 0);
  if (sentThisHour >= 5) throw httpError_('Too many codes requested. Please try again in an hour.', 429);

  if (MailApp.getRemainingDailyQuota() < 1) {
    throw httpError_('Login emails are temporarily unavailable today. Please try again tomorrow or contact us on WhatsApp.', 503);
  }

  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put(key, JSON.stringify({ hash: sha256_(code + email), sentAt: Date.now(), tries: 0 }), OTP_TTL_SEC);
  cache.put(hourKey, String(sentThisHour + 1), 3600);

  const brand = 'Aten';
  MailApp.sendEmail({
    to: email,
    subject: code + ' is your ' + brand + ' login code',
    name: brand,
    body: 'Your ' + brand + ' login code is ' + code + '\n\nIt expires in 10 minutes. If you did not request this, you can ignore this email.',
    htmlBody:
      '<div style="font-family:Arial,sans-serif;font-size:15px;color:#121417">' +
      '<p>Your ' + brand + ' login code is</p>' +
      '<p style="font-size:30px;font-weight:700;letter-spacing:6px;color:#D92B3A;margin:12px 0">' + code + '</p>' +
      '<p style="color:#555">It expires in 10 minutes. If you did not request this, you can ignore this email.</p></div>',
  });
  return { ok: true };
}

/**
 * Step 2: check the code, create the account on sign-up, return a session token.
 * data: { email, otp, intent, name?, phone? }
 */
function verifyOtp_(d) {
  const email = normalizeEmail_(d.email);
  const cache = CacheService.getScriptCache();
  const key = 'otp_' + sha256_(email);
  const rec = JSON.parse(cache.get(key) || 'null');
  if (!rec) throw httpError_('The code expired. Please request a new one.', 400);
  if (rec.tries >= OTP_MAX_ATTEMPTS) {
    cache.remove(key);
    throw httpError_('Too many wrong attempts. Please request a new code.', 429);
  }
  if (sha256_(String(d.otp || '').trim() + email) !== rec.hash) {
    rec.tries++;
    cache.put(key, JSON.stringify(rec), OTP_TTL_SEC);
    throw httpError_('That code is incorrect. Please check and try again.', 400);
  }
  cache.remove(key);

  let user = findByNormalized_('users', 'email', email, normalizeEmail_);
  const now = new Date().toISOString();
  if (!user) {
    if (d.intent !== 'signup') throw httpError_('No account with this email. Please sign up first.', 404);
    const phone = normalizePhone_(d.phone);
    if (findByNormalized_('users', 'phone', phone, normalizePhone_)) {
      throw httpError_('This mobile number is already registered. Please sign in with your email.', 409);
    }
    user = insertRow_('users', { uid: 'email:' + email, name: clean_(d.name), phone: phone, email: email, last_seen: now });
  } else {
    updateRow_('users', user.id, { last_seen: now });
  }
  const who = { emailVerified: true, email: email, phoneVerified: false };
  return { token: signSession_(user), user: publicUser_(user, who) };
}


/* -----------------------------------------------------------------
   Email verification for enquiry forms (no accounts / no login).
   verify.send  { email, name?, phone? }  → emails a 6-digit code
   verify.check { email, otp, name?, phone? } → returns a signed token
   The token is sent with every enquiry; the email inside it is the
   verified one. The browser remembers it, so the same person isn't
   asked for a new code on every form.
------------------------------------------------------------------ */
function verifySend_(d) {
  const email = normalizeEmail_(d.email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw httpError_('Enter a valid email address', 400);

  const cache = CacheService.getScriptCache();
  const key = 'otp_' + sha256_(email);
  const prev = JSON.parse(cache.get(key) || 'null');
  if (prev && Date.now() - prev.sentAt < 45000) throw httpError_('A code was just sent. Please wait a moment before asking again.', 429);
  const hourKey = 'otph_' + sha256_(email);
  const sentThisHour = Number(cache.get(hourKey) || 0);
  if (sentThisHour >= 6) throw httpError_('Too many codes requested. Please try again in an hour.', 429);
  if (MailApp.getRemainingDailyQuota() < 1) {
    throw httpError_('We can’t send codes right now. Please call or WhatsApp us instead.', 503);
  }

  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put(key, JSON.stringify({ hash: sha256_(code + email), sentAt: Date.now(), tries: 0 }), OTP_TTL_SEC);
  cache.put(hourKey, String(sentThisHour + 1), 3600);

  const hello = clean_(d.name) ? 'Hi ' + clean_(d.name).split(' ')[0] + ',' : 'Hello,';
  MailApp.sendEmail({
    to: email,
    subject: code + ' is your Aten verification code',
    name: 'Aten',
    body: hello + '\n\nYour verification code is ' + code + '\n\nIt expires in 10 minutes. If you did not request this, you can ignore this email.',
    htmlBody:
      '<div style="font-family:Arial,sans-serif;font-size:15px;color:#00072d">' +
      '<p>' + hello + '</p><p>Your verification code is</p>' +
      '<p style="font-size:30px;font-weight:700;letter-spacing:6px;color:#d92b3a;margin:12px 0">' + code + '</p>' +
      '<p style="color:#555">It expires in 10 minutes. If you did not request this, you can ignore this email.</p></div>',
  });
  return { ok: true };
}

function verifyCheck_(d) {
  const email = normalizeEmail_(d.email);
  const cache = CacheService.getScriptCache();
  const key = 'otp_' + sha256_(email);
  const rec = JSON.parse(cache.get(key) || 'null');
  if (!rec) throw httpError_('The code expired. Please request a new one.', 400);
  if (rec.tries >= OTP_MAX_ATTEMPTS) {
    cache.remove(key);
    throw httpError_('Too many wrong attempts. Please request a new code.', 429);
  }
  if (sha256_(String(d.otp || '').trim() + email) !== rec.hash) {
    rec.tries++;
    cache.put(key, JSON.stringify(rec), OTP_TTL_SEC);
    throw httpError_('That code is incorrect. Please check and try again.', 400);
  }
  cache.remove(key);

  // one row per email in "users" (keeps name/phone up to date for the team)
  const name = clean_(d.name);
  const phone = d.phone ? normalizePhone_(d.phone) : '';
  const now = new Date().toISOString();
  let user = findByNormalized_('users', 'email', email, normalizeEmail_);
  if (!user) {
    user = insertRow_('users', { uid: 'email:' + email, name: name, phone: phone, email: email, last_seen: now });
  } else {
    const patch = { last_seen: now };
    if (name) patch.name = name;
    if (phone) patch.phone = phone;
    updateRow_('users', user.id, patch);
    Object.assign(user, patch);
  }
  const who = { emailVerified: true, email: email, phoneVerified: false };
  return { token: signSession_(user), user: publicUser_(user, who) };
}

/** Called when the site opens: returns the fresh profile (name, admin flag) */
function authSync_(d, ctx) {
  const who = verifyToken_(ctx.token);
  if (who.kind === 'firebase') {
    // future mobile-OTP path
    if (!who.phone) return { needsPhone: true };
    let user = who.userId ? findBy_('users', 'id', who.userId) : null;
    const name = clean_(d.name) || who.name || (user && user.name) || '';
    if (!user) user = insertRow_('users', { uid: who.uid, name: name, phone: who.phone, email: who.email || '', last_seen: new Date().toISOString() });
    else updateRow_('users', user.id, { name: name, phone: who.phone, last_seen: new Date().toISOString() });
    user.name = name;
    return { user: publicUser_(user, who) };
  }
  const user = findBy_('users', 'id', who.userId);
  if (clean_(d.name) && clean_(d.name) !== user.name) {
    updateRow_('users', user.id, { name: clean_(d.name) });
    user.name = clean_(d.name);
  }
  return { user: publicUser_(user, who) };
}

function findByNormalized_(table, col, value, norm) {
  if (!value) return null;
  return readAll_(table).find(r => r[col] && norm(r[col]) === value) || null;
}

// =================================================================
//  CATALOG (public read, cached)
// =================================================================
function getCatalog_() {
  const props = PropertiesService.getScriptProperties();
  const ver = props.getProperty('CATALOG_VER') || '1';
  const cache = CacheService.getScriptCache();
  const countStr = cache.get('cat_' + ver + '_n');
  if (countStr) {
    const n = Number(countStr);
    const keys = [];
    for (let i = 0; i < n; i++) keys.push('cat_' + ver + '_' + i);
    const parts = cache.getAll(keys);
    if (Object.keys(parts).length === n) {
      return JSON.parse(keys.map(k => parts[k]).join(''));
    }
  }
  const catalog = buildCatalog_();
  const str = JSON.stringify(catalog);
  const size = 90000; // CacheService limit is 100KB per key
  const chunks = {};
  let n = 0;
  for (let i = 0; i < str.length; i += size) chunks['cat_' + ver + '_' + (n++)] = str.slice(i, i + size);
  chunks['cat_' + ver + '_n'] = String(n);
  try { cache.putAll(chunks, 21600); } catch (e) { /* too big to cache — still fine */ }
  return catalog;
}

function buildCatalog_() {
  const projects = readAll_('projects')
    .filter(p => String(p.published).toUpperCase() !== 'FALSE')
    .map(parseProject_)
    .sort((a, b) => String(b.created_at).localeCompare(String(a.created_at)));
  const testimonials = readAll_('testimonials')
    .map(t => ({ // never expose customer phone publicly
      id: t.id, name: t.name, review: t.review, service_type: t.service_type,
      isHome: truthy_(t.isHome), page: t.page, customer_type: t.customer_type,
      rating: Number(t.rating) || 0, customer_image: t.customer_image, created_at: t.created_at,
    }))
    .sort((a, b) => String(b.created_at).localeCompare(String(a.created_at)));
  const engineering = readAll_('engineering_projects')
    .filter(e => String(e.published).toUpperCase() !== 'FALSE')
    .sort((a, b) => (Number(a.sort_order) || 999) - (Number(b.sort_order) || 999) || Number(a.id) - Number(b.id))
    .map(e => ({ id: e.id, title: e.title, type: e.type, location: e.location, scope: e.scope, image: e.image }));
  return { generated_at: new Date().toISOString(), projects: projects, testimonials: testimonials, engineering: engineering };
}

function bustCatalog_() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('CATALOG_VER', String(Number(props.getProperty('CATALOG_VER') || '1') + 1));
}

function parseProject_(p) {
  const out = Object.assign({}, p);
  JSON_COLUMNS.forEach(c => { out[c] = parseJson_(p[c]); });
  return out;
}

// =================================================================
//  ENQUIRIES
// =================================================================
function createEnquiry_(d, ctx) {
  const table = d.table;
  const allowed = ENQUIRY_FIELDS[table];
  if (!allowed) throw httpError_('Invalid enquiry type', 400);
  const { user } = requireUser_(ctx);

  const row = {
    user_id: user.id,
    name: clean_(d.name) || user.name,
    phone: d.phone ? normalizePhone_(d.phone) : user.phone,
    status: 'New',
  };
  allowed.forEach(f => { if (d[f] !== undefined && d[f] !== null && f !== 'email') row[f] = String(d[f]).slice(0, 2000); });
  if (TABLES[table].indexOf('email') > -1) row.email = user.email; // the verified address

  // simple flood protection: max 20 enquiries per user per hour
  const cache = CacheService.getScriptCache();
  const rk = 'rate_' + user.id;
  const count = Number(cache.get(rk) || 0);
  if (count >= 20) throw httpError_('Too many requests. Please try again later.', 429);
  cache.put(rk, String(count + 1), 3600);

  const inserted = insertRow_(table, row);
  notifyNewLead_(table, inserted);
  return { id: inserted.id, message: 'Enquiry saved' };
}

/**
 * Gated project landing pages (e.g. inspire.atengroup.co).
 * data: { project_slug, project_title, action, name?, phone? }
 * Needs a verified-email token (verify.check). Saves a row in project_leads
 * and returns that project's private rows from the project_private tab.
 */
function unlockProject_(d, ctx) {
  const slug = slugify_(d.project_slug);
  if (!slug) throw httpError_('Missing project', 400);
  const { user } = requireUser_(ctx);
  const rows = readAll_('project_private').filter(r => String(r.project_slug) === slug);
  if (!rows.length) throw httpError_('Plans for this project are not ready yet. Please WhatsApp us.', 404);

  const action = clean_(d.action) || 'Unlocked price list and plans';
  // skip duplicate rows when the same person repeats the same action within 30 minutes
  const since = new Date(Date.now() - 30 * 60000).toISOString();
  const dup = readAll_('project_leads').some(r =>
    String(r.user_id) === String(user.id) && String(r.project_slug) === slug &&
    String(r.action) === action && String(r.created_at) > since);
  if (!dup) {
    createEnquiry_({
      table: 'project_leads', project_slug: slug, project_title: clean_(d.project_title) || slug,
      action: action, name: d.name, phone: d.phone,
    }, ctx);
  }
  const items = {};
  rows.forEach(r => { items[String(r.key)] = r.value; });
  return { slug: slug, items: items };
}

/**
 * Direct enquiry from a project landing page: no login, no email code.
 * data: { project_slug, project_title, action, name, phone, email? }
 * Saves a row in project_leads (linked to a users row found by phone or email)
 * and returns that project's private items (cost sheet, plans, ZIP pack).
 */
function enquireProject_(d) {
  const slug = slugify_(d.project_slug);
  if (!slug) throw httpError_('Missing project', 400);
  const name = clean_(d.name);
  if (!name) throw httpError_('Please enter your name', 400);
  const phone = normalizePhone_(d.phone);
  if (!/^\+91[6-9]\d{9}$/.test(phone)) throw httpError_('Enter a valid 10-digit mobile number', 400);
  const email = d.email ? normalizeEmail_(d.email) : '';
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw httpError_('Enter a valid email address', 400);

  // flood protection: 8 per number per hour, 300 per project per hour
  const cache = CacheService.getScriptCache();
  const pk = 'penq_' + sha256_(phone), gk = 'penq_all_' + slug;
  const pc = Number(cache.get(pk) || 0), gc = Number(cache.get(gk) || 0);
  if (pc >= 8 || gc >= 300) throw httpError_('Too many requests. Please call or WhatsApp us instead.', 429);
  cache.put(pk, String(pc + 1), 3600); cache.put(gk, String(gc + 1), 3600);

  const now = new Date().toISOString();
  let user = findByNormalized_('users', 'phone', phone, normalizePhone_) ||
             (email ? findByNormalized_('users', 'email', email, normalizeEmail_) : null);
  if (!user) {
    user = insertRow_('users', { uid: 'phone:' + phone, name: name, phone: phone, email: email, last_seen: now });
  } else {
    const patch = { last_seen: now };
    if (!user.name) patch.name = name;
    if (!user.phone) patch.phone = phone;
    if (email && !user.email) patch.email = email;
    updateRow_('users', user.id, patch);
  }

  let action = clean_(d.action) || 'Enquiry';
  if (email) action = (action + ' | email: ' + email).slice(0, 2000);
  const since = new Date(Date.now() - 30 * 60000).toISOString();
  const dup = readAll_('project_leads').some(r =>
    String(r.user_id) === String(user.id) && String(r.project_slug) === slug &&
    String(r.action) === action && String(r.created_at) > since);
  if (!dup) {
    const row = insertRow_('project_leads', {
      user_id: user.id, name: name, phone: phone, project_slug: slug,
      project_title: clean_(d.project_title) || slug, action: action, status: 'New',
    });
    notifyNewLead_('project_leads', row);
  }
  const items = {};
  readAll_('project_private').filter(r => String(r.project_slug) === slug).forEach(r => { items[String(r.key)] = r.value; });
  return { slug: slug, items: items };
}

/** Insert or update one key in project_private */
function setPrivate_(slug, key, value, onlyIfMissing) {
  const row = readAll_('project_private').find(r => String(r.project_slug) === slug && String(r.key) === key);
  if (row) { if (!onlyIfMissing) updateRow_('project_private', row.id, { value: value }); return; }
  insertRow_('project_private', { project_slug: slug, key: key, value: value });
}

/**
 * Run once after uploading the private files for Salarpuria Inspire to
 * Drive → ATEN Website Files → projects → salarpuria-inspire.
 * Each file name (without extension) becomes its key, e.g. masterplan.webp → masterplan.
 * Run it again whenever you replace a file.
 */
function linkInspireFiles() {
  const n = linkProjectFiles_('salarpuria-inspire', 'Salarpuria-Inspire-Price-List-and-Plans.zip');
  // rate-card numbers used to work out the floor-wise prices (edit them in the sheet later)
  setPrivate_('salarpuria-inspire', 'floor_rise_per_sqft', 25, true);
  setPrivate_('salarpuria-inspire', 'floor_rise_gst', 0.05, true);
  Logger.log('Linked ' + n + ' files for salarpuria-inspire, and built the download pack');
}

/**
 * Links every file in Drive → ATEN Website Files → projects → <slug> into project_private
 * (key = file name without extension) and builds one ZIP of all of them, saved in the
 * same folder. The ZIP's download link is stored under the key "pack"; the landing
 * page downloads it automatically once the enquiry is saved.
 */
function linkProjectFiles_(slug, zipName) {
  const folder = getOrCreateFolder_(getOrCreateFolder_(rootFolder_(), 'projects'), slug);
  const old = folder.getFilesByName(zipName);
  while (old.hasNext()) old.next().setTrashed(true);

  const files = folder.getFiles();
  const blobs = [];
  let n = 0;
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed && f.isTrashed()) continue;
    if (f.getName() === zipName) continue;
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const info = fileInfo_(f);
    const key = f.getName().replace(/\.[^.]+$/, '').toLowerCase();
    const url = /^image\//.test(info.mimeType) ? info.url + '=w2400' : 'https://drive.google.com/file/d/' + info.id + '/view';
    setPrivate_(slug, key, url, false);
    blobs.push(f.getBlob().setName(f.getName()));
    n++;
  }
  if (blobs.length) {
    const zip = folder.createFile(Utilities.zip(blobs, zipName));
    zip.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    setPrivate_(slug, 'pack', 'https://drive.google.com/uc?export=download&id=' + zip.getId(), false);
  }
  return n;
}

function checkTable_(t) {
  if (!ENQUIRY_FIELDS[t]) throw httpError_('Invalid table', 400);
}

function listEnquiries_(d) {
  checkTable_(d.table);
  const items = readAll_(d.table).sort((a, b) => String(b.created_at).localeCompare(String(a.created_at)));
  return { items: items };
}

function allEnquiries_() {
  const out = {};
  Object.keys(ENQUIRY_FIELDS).forEach(t => { out[t] = readAll_(t); });
  return { tables: out };
}

function adminOverview_() {
  const counts = {};
  let recent = [];
  Object.keys(ENQUIRY_FIELDS).forEach(t => {
    const rows = readAll_(t);
    counts[t] = { total: rows.length, open: rows.filter(r => !r.status || r.status === 'New').length };
    recent = recent.concat(rows.map(r => Object.assign({ table: t }, r)));
  });
  recent.sort((a, b) => String(b.created_at).localeCompare(String(a.created_at)));
  return {
    counts: counts,
    projects: readAll_('projects').length,
    testimonials: readAll_('testimonials').length,
    users: readAll_('users').length,
    recent: recent.slice(0, 10),
    emailsLeftToday: MailApp.getRemainingDailyQuota(),
  };
}

function updateEnquiry_(d) {
  checkTable_(d.table);
  const editable = ENQUIRY_FIELDS[d.table].concat(['status', 'notes', 'name', 'phone']);
  const patch = {};
  editable.forEach(f => { if (d.fields && d.fields[f] !== undefined) patch[f] = d.fields[f]; });
  updateRow_(d.table, d.id, patch);
  return { ok: true };
}

/** Optional email alert for every new lead. Set Script Property LEAD_EMAIL to enable. */
function notifyNewLead_(table, row) {
  const to = PropertiesService.getScriptProperties().getProperty('LEAD_EMAIL');
  if (!to) return;
  try {
    const lines = Object.keys(row).filter(k => row[k] !== '' && row[k] != null).map(k => k + ': ' + row[k]);
    MailApp.sendEmail(to, 'New lead: ' + table.replace('_', ' ') + ' — ' + (row.name || row.phone), lines.join('\n'));
  } catch (e) { console.warn('mail failed', e); }
}

// =================================================================
//  TESTIMONIALS
// =================================================================
function myTestimonials_(ctx) {
  const { user } = requireUser_(ctx);
  const p = normalizePhone_(user.phone);
  return { items: readAll_('testimonials').filter(t => normalizePhone_(t.customer_phone) === p) };
}

function saveTestimonial_(d, ctx) {
  const { user, fb } = requireUser_(ctx);
  const admin = isAdmin_(fb);
  const patch = {};
  TESTIMONIAL_FIELDS.forEach(f => { if (d[f] !== undefined) patch[f] = String(d[f]).slice(0, 3000); });
  if (patch.rating) patch.rating = Math.max(1, Math.min(5, Number(patch.rating) || 5));

  if (d.id) {
    const existing = findBy_('testimonials', 'id', d.id);
    if (!existing) throw httpError_('Not found', 404);
    if (!admin && normalizePhone_(existing.customer_phone) !== normalizePhone_(user.phone)) {
      throw httpError_('You can only edit your own review', 403);
    }
    updateRow_('testimonials', d.id, patch);
    bustCatalog_();
    return { id: d.id };
  }
  patch.customer_phone = user.phone;
  patch.isHome = false; // admin decides what shows on the home page
  if (!patch.name) patch.name = user.name;
  const row = insertRow_('testimonials', patch);
  bustCatalog_();
  return { id: row.id };
}

function deleteTestimonial_(d, ctx) {
  const { user, fb } = requireUser_(ctx);
  const existing = findBy_('testimonials', 'id', d.id);
  if (!existing) throw httpError_('Not found', 404);
  if (!isAdmin_(fb) && normalizePhone_(existing.customer_phone) !== normalizePhone_(user.phone)) {
    throw httpError_('You can only delete your own review', 403);
  }
  deleteRow_('testimonials', d.id);
  bustCatalog_();
  return { ok: true };
}

function adminUpdateTestimonial_(d) {
  const patch = {};
  TESTIMONIAL_FIELDS.concat(['isHome']).forEach(f => { if (d.fields && d.fields[f] !== undefined) patch[f] = d.fields[f]; });
  updateRow_('testimonials', d.id, patch);
  bustCatalog_();
  return { ok: true };
}

// =================================================================
//  PROJECTS
// =================================================================
function saveProject_(d) {
  const p = d.project || d;
  const patch = {};
  PROJECT_FIELDS.forEach(f => {
    if (p[f] === undefined) return;
    patch[f] = JSON_COLUMNS.indexOf(f) > -1 && typeof p[f] !== 'string' ? JSON.stringify(p[f]) : p[f];
  });
  if (!patch.title && !p.id) throw httpError_('Title is required', 400);

  {
    let slug = slugify_(patch.slug || patch.title || '');
    if (!slug && p.id) slug = (findBy_('projects', 'id', p.id) || {}).slug;
    // make slug unique
    const all = readAll_('projects');
    let base = slug, i = 2;
    while (all.some(r => r.slug === slug && String(r.id) !== String(p.id || ''))) slug = base + '-' + (i++);
    patch.slug = slug;
    patch.updated_at = new Date().toISOString();

    let id = p.id;
    if (id) {
      if (!findBy_('projects', 'id', id)) throw httpError_('Project not found', 404);
      updateRow_('projects', id, patch);
    } else {
      if (patch.published === undefined) patch.published = true;
      id = insertRow_('projects', patch).id;
    }
    bustCatalog_();
    return { id: id, slug: slug };
  }
}

function importProjects_(d) {
  const rows = d.rows || [];
  const results = [];
  rows.forEach(r => {
    try { results.push(Object.assign({ ok: true }, saveProject_({ project: r }))); }
    catch (e) { results.push({ ok: false, title: r.title, error: String(e.message || e) }); }
  });
  return { results: results };
}

function saveEngineering_(d) {
  const item = d.item || {};
  const patch = {};
  ENG_FIELDS.forEach(f => { if (item[f] !== undefined) patch[f] = item[f]; });
  if (!item.id && !clean_(patch.title)) throw httpError_('Title is required', 400);
  let id = item.id;
  if (id) updateRow_('engineering_projects', id, patch);
  else {
    if (patch.published === undefined) patch.published = true;
    id = insertRow_('engineering_projects', patch).id;
  }
  bustCatalog_();
  return { id: id };
}

// =================================================================
//  ADMINS
// =================================================================
function addAdmin_(d) {
  const email = normalizeEmail_(d.email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw httpError_('Enter a valid email address', 400);
  if (readAll_('admin').some(a => normalizeEmail_(a.email) === email)) throw httpError_('Already an admin', 409);
  const row = insertRow_('admin', { name: clean_(d.name), email: email, phone: d.phone ? normalizePhone_(d.phone) : '' });
  return { item: row };
}

function removeAdmin_(d) {
  const admins = readAll_('admin');
  if (admins.length <= 1) throw httpError_('At least one admin is required', 400);
  deleteRow_('admin', d.id);
  return { ok: true };
}

// =================================================================
//  DRIVE UPLOADS
// =================================================================
function rootFolder_() {
  const id = PropertiesService.getScriptProperties().getProperty('DRIVE_ROOT_ID');
  if (!id) throw httpError_('Run setup() first', 500);
  return DriveApp.getFolderById(id);
}

function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/**
 * data: { folder: 'projects'|'developers'|'testimonials'|'misc', sub?: 'project-slug',
 *         filename, mimeType, base64 }
 * Admins can upload anywhere; regular users only to 'testimonials'.
 */
function upload_(d, ctx) {
  const fb = verifyToken_(ctx.token);
  const admin = isAdmin_(fb);
  const folderName = UPLOAD_FOLDERS.indexOf(d.folder) > -1 ? d.folder : 'misc';
  if (!admin) {
    requireUser_(ctx);
    const mime = d.mimeType || '';
    if (folderName === 'testimonials') {
      if (!/^image\//.test(mime)) throw httpError_('Only images allowed', 400);
    } else if (folderName === 'enquiries') {
      if (!/^image\//.test(mime) && mime !== 'application/pdf') throw httpError_('Please attach PDF or image files', 400);
      if ((d.base64 || '').length > 14 * 1024 * 1024) throw httpError_('Each attachment must be under 10 MB', 400);
    } else {
      throw httpError_('Admin only', 403);
    }
  }
  const bytes = Utilities.base64Decode(d.base64 || '');
  if (!bytes.length) throw httpError_('Empty file', 400);
  if (bytes.length > MAX_UPLOAD_BYTES) throw httpError_('File too large (max 25 MB)', 400);

  let folder = getOrCreateFolder_(rootFolder_(), folderName);
  if (d.sub) folder = getOrCreateFolder_(folder, slugify_(d.sub) || 'general');

  const safeName = String(d.filename || 'file').replace(/[^\w.\- ]+/g, '_').slice(0, 120);
  const blob = Utilities.newBlob(bytes, d.mimeType || 'application/octet-stream', safeName);
  const file = folder.createFile(blob);
  // customer attachments stay private (only the Drive owner can open them)
  if (folderName !== 'enquiries') file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return fileInfo_(file);
}

function fileInfo_(file) {
  const id = file.getId();
  const mime = file.getMimeType();
  const isImage = /^image\//.test(mime);
  return {
    id: id,
    name: file.getName(),
    mimeType: mime,
    size: file.getSize(),
    // images: Google's image CDN (append =w800 etc. for resizing). others: Drive viewer link
    url: isImage ? 'https://lh3.googleusercontent.com/d/' + id : 'https://drive.google.com/file/d/' + id + '/view',
    download_url: 'https://drive.google.com/uc?export=download&id=' + id,
    created_at: file.getDateCreated().toISOString(),
  };
}

function listUploads_(d) {
  let folder = getOrCreateFolder_(rootFolder_(), UPLOAD_FOLDERS.indexOf(d.folder) > -1 ? d.folder : 'projects');
  const out = [];
  const walk = (f, depth) => {
    const files = f.getFiles();
    while (files.hasNext() && out.length < 500) {
      const file = files.next();
      if (!d.imagesOnly || /^image\//.test(file.getMimeType())) out.push(Object.assign(fileInfo_(file), { folder: f.getName() }));
    }
    if (depth < 2) {
      const subs = f.getFolders();
      while (subs.hasNext()) walk(subs.next(), depth + 1);
    }
  };
  if (d.sub) folder = getOrCreateFolder_(folder, slugify_(d.sub));
  walk(folder, 0);
  out.sort((a, b) => b.created_at.localeCompare(a.created_at));
  return { items: out };
}

/** Safety: only touch files that live inside our website folder */
function assertInsideRoot_(file) {
  const rootId = rootFolder_().getId();
  const stack = [];
  let parents = file.getParents();
  while (parents.hasNext()) stack.push({ f: parents.next(), depth: 0 });
  while (stack.length) {
    const { f, depth } = stack.pop();
    if (f.getId() === rootId) return;
    if (depth > 5) continue;
    const ps = f.getParents();
    while (ps.hasNext()) stack.push({ f: ps.next(), depth: depth + 1 });
  }
  throw httpError_('File is not part of the website folder', 403);
}

function deleteUpload_(d) {
  const file = DriveApp.getFileById(extractFileId_(d.id || d.url));
  assertInsideRoot_(file);
  file.setTrashed(true);
  return { ok: true };
}

function renameUpload_(d) {
  const file = DriveApp.getFileById(extractFileId_(d.id || d.url));
  assertInsideRoot_(file);
  file.setName(String(d.name || file.getName()).slice(0, 120));
  return fileInfo_(file);
}

/** Copies a file from a public URL (e.g. old Supabase storage) into Drive */
function uploadFromUrl_(d) {
  const url = String(d.url || '');
  if (!/^https:\/\//.test(url)) throw httpError_('Only https links can be copied', 400);
  if (/googleusercontent\.com|drive\.google\.com/.test(url)) throw httpError_('Already on Google Drive', 400);
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (res.getResponseCode() !== 200) throw httpError_('Could not download (' + res.getResponseCode() + ')', 400);
  const blob = res.getBlob();
  if (blob.getBytes().length > MAX_UPLOAD_BYTES) throw httpError_('File too large', 400);
  let name = decodeURIComponent(url.split('?')[0].split('/').pop() || 'file').replace(/[^\w.\- ]+/g, '_').slice(0, 120);
  blob.setName(name);
  const folderName = UPLOAD_FOLDERS.indexOf(d.folder) > -1 ? d.folder : 'misc';
  let folder = getOrCreateFolder_(rootFolder_(), folderName);
  if (d.sub) folder = getOrCreateFolder_(folder, slugify_(d.sub) || 'general');
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return fileInfo_(file);
}

function extractFileId_(s) {
  s = String(s || '');
  const m = s.match(/\/d\/([\w-]{20,})/) || s.match(/[?&]id=([\w-]{20,})/) || s.match(/^([\w-]{20,})$/);
  if (!m) throw httpError_('Invalid file id', 400);
  return m[1];
}

// =================================================================
//  PUBLISH (rebuild the site so the static snapshot is fresh)
// =================================================================
function triggerDeploy_() {
  const hook = PropertiesService.getScriptProperties().getProperty('DEPLOY_HOOK_URL');
  if (!hook) return { ok: false, message: 'DEPLOY_HOOK_URL not set — live data still updates within a minute.' };
  const res = UrlFetchApp.fetch(hook, { method: 'post', muteHttpExceptions: true });
  return { ok: res.getResponseCode() < 300, message: 'Rebuild started. The site updates in 1–2 minutes.' };
}

/** Adds a "Website" menu to the spreadsheet for non-technical editing */
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('🌐 Website')
      .addItem('Refresh website data now', 'menuRefresh')
      .addItem('Rebuild website', 'menuRebuild')
      .addToUi();
  } catch (e) { /* not opened from the sheet */ }
}
function menuRefresh() { bustCatalog_(); SpreadsheetApp.getUi().alert('Done. Visitors will see the changes on their next visit.'); }
function menuRebuild() { bustCatalog_(); SpreadsheetApp.getUi().alert(triggerDeploy_().message); }
/** Editing the sheet by hand also refreshes the site data */
function onEdit() { try { bustCatalog_(); } catch (e) {} }

// =================================================================
//  SHEET HELPERS (tiny ORM)
// =================================================================
let _ss = null;
function ss_() {
  if (_ss) return _ss;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  _ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  return _ss;
}

function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw httpError_('Missing tab "' + name + '". Run setup().', 500);
  return sh;
}

function headers_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
}

function readAll_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const h = headers_(sh);
  return sh.getRange(2, 1, last - 1, h.length).getValues()
    .filter(r => r.some(v => v !== ''))
    .map(r => {
      const o = {};
      h.forEach((k, i) => { o[k] = r[i] instanceof Date ? r[i].toISOString() : r[i]; });
      return o;
    });
}

function findBy_(name, col, value) {
  return readAll_(name).find(r => String(r[col]) === String(value)) || null;
}

function rowIndexById_(sh, id) {
  const h = headers_(sh);
  const idCol = h.indexOf('id') + 1;
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, idCol, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function insertRow_(name, obj) {
  const lock = LockService.getScriptLock();
  const gotLock = lock.tryLock(10000);
  try {
    const sh = sheet_(name);
    const h = headers_(sh);
    const idCol = h.indexOf('id') + 1;
    let nextId = 1;
    if (sh.getLastRow() >= 2) {
      const ids = sh.getRange(2, idCol, sh.getLastRow() - 1, 1).getValues().map(r => Number(r[0]) || 0);
      nextId = Math.max.apply(null, ids.concat([0])) + 1;
    }
    const row = Object.assign({}, obj, { id: nextId, created_at: obj.created_at || new Date().toISOString() });
    sh.appendRow(h.map(k => toCell_(k, row[k])));
    return row;
  } finally {
    if (gotLock) lock.releaseLock();
  }
}

function updateRow_(name, id, patch) {
  const sh = sheet_(name);
  const r = rowIndexById_(sh, id);
  if (r < 0) throw httpError_('Row not found', 404);
  const h = headers_(sh);
  // write only the changed cells (untouched cells keep their exact formatting)
  h.forEach((k, i) => {
    if (patch[k] !== undefined && k !== 'id') sh.getRange(r, i + 1).setValue(toCell_(k, patch[k]));
  });
}

function deleteRow_(name, id) {
  const sh = sheet_(name);
  const r = rowIndexById_(sh, id);
  if (r < 0) throw httpError_('Row not found', 404);
  sh.deleteRow(r);
}

function toCell_(key, v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'object') return JSON.stringify(v);
  if (typeof v === 'boolean' || typeof v === 'number') return v;
  const str = String(v);
  // leading ' keeps +91 numbers as text and blocks formula injection (=, +, -, @)
  if (/phone$/.test(key) || key === 'uid' || /^[=+\-@]/.test(str)) return "'" + str;
  return str;
}

// =================================================================
//  UTILS
// =================================================================
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function httpError_(msg, status) { const e = new Error(msg); e.status = status; return e; }
function parseJson_(v) {
  if (v === '' || v === null || v === undefined) return [];
  if (typeof v !== 'string') return v;
  try { return JSON.parse(v); } catch (e) {
    // allow hand-typed lists: one per line or comma separated
    return v.split(/\n|,/).map(s => s.trim()).filter(Boolean);
  }
}
function truthy_(v) { return v === true || v === 1 || String(v).toUpperCase() === 'TRUE' || String(v) === '1'; }
function normalizeEmail_(e) { return String(e || '').trim().toLowerCase(); }
function clean_(s) { return s == null ? '' : String(s).trim().slice(0, 200); }
function slugify_(s) {
  return String(s || '').toLowerCase().trim().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 80);
}
function normalizePhone_(raw) {
  let s = String(raw || '').replace(/[^\d+]/g, '');
  if (!s) return '';
  if (s[0] !== '+') {
    if (s.length === 10) s = '91' + s;
    s = '+' + s;
  }
  return s;
}
function sha256_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}
