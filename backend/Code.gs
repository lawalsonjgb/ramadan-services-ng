/**
 * Ramadan Digital & General Services — Google Sheets + Email OTP Backend
 * Works both inside a Google Sheet (Extensions -> Apps Script)
 * and as a standalone project at https://script.google.com/
 */

const ADMIN_EMAIL = "rdcjangebe@gmail.com";
const OTP_TTL_SEC = 600;           // 10 minutes
const OTP_COOLDOWN_SEC = 60;       // 1 OTP email per 60 seconds
const MAX_OTP_ATTEMPTS = 5;
const ADMIN_SESSION_TTL = 21600;   // 6 hours (Apps Script cache max)
const CUST_SESSION_TTL = 21600;    // 6 hours
const REQUEST_HEADERS = [
  "id", "date", "customer", "customerId", "customerEmail",
  "phone", "category", "service", "amount", "status",
  "paymentStatus", "paymentMethod", "paymentRef", "paymentDate",
  "details", "notes"
];
const CONFIG_HEADERS = ["key", "valueJson", "updatedAt"];
const CUSTOMER_HEADERS = ["id", "name", "email", "phone", "salt", "passwordHash", "createdAt"];
const ALLOWED_CONFIG_KEYS = ["settings", "pricing", "services", "onlineForms", "bankLinks", "extraBanks"];

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sha256Hex_(input) {
  return Utilities
    .computeDigest(Utilities.DigestAlgorithm.SHA_256, String(input))
    .map(function (b) { return (b < 0 ? b + 256 : b).toString(16).padStart(2, "0"); })
    .join("");
}

function safeEq_(a, b) {
  if (typeof a !== "string" || typeof b !== "string" || a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function makeSalt_() {
  return sha256Hex_(Utilities.getUuid() + ":" + Date.now()).slice(0, 32);
}

function hashPassword_(salt, pw) {
  return sha256Hex_("rdg_cust_v1:" + salt + ":" + String(pw));
}

function generateOtp_() {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    Utilities.getUuid() + ":" + Date.now()
  );
  const num = (((digest[0] & 0xff) << 24) |
               ((digest[1] & 0xff) << 16) |
               ((digest[2] & 0xff) << 8)  |
               (digest[3] & 0xff)) >>> 0;
  return String(num % 1000000).padStart(6, "0");
}

function nowWat_() {
  return Utilities.formatDate(new Date(), "Africa/Lagos", "yyyy-MM-dd HH:mm");
}

function normPhone_(p) {
  return String(p || "").replace(/\D/g, "");
}

function safeText_(val, maxLen) {
  const s = String(val == null ? "" : val).trim();
  const clipped = maxLen ? s.slice(0, maxLen) : s;
  // Prevent spreadsheet formula injection
  return /^[=+\-@]/.test(clipped) ? "'" + clipped : clipped;
}

function unquoteCell_(val) {
  const s = String(val == null ? "" : val);
  return s.startsWith("'") ? s.slice(1) : s;
}

function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty("SHEET_ID");
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); } catch (_) {}
  }
  const created = SpreadsheetApp.create("Ramadan Digital Database");
  props.setProperty("SHEET_ID", created.getId());
  return created;
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  } else if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function ensureSheets_() {
  const ss = getSpreadsheet_();
  return {
    ss: ss,
    requests: ensureSheet_(ss, "Requests", REQUEST_HEADERS),
    config: ensureSheet_(ss, "Config", CONFIG_HEADERS),
    customers: ensureSheet_(ss, "Customers", CUSTOMER_HEADERS)
  };
}

function readRows_(sheet, headers) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const values = sheet.getRange(2, 1, last - 1, headers.length).getValues();
  return values.map(function (row, idx) {
    const obj = { _row: idx + 2 };
    headers.forEach(function (h, i) {
      let v = row[i];
      if (v instanceof Date) {
        v = Utilities.formatDate(v, "Africa/Lagos", "yyyy-MM-dd HH:mm");
      } else if (h === "amount") {
        v = Number(v) || 0;
      } else {
        v = unquoteCell_(v);
      }
      obj[h] = v;
    });
    return obj;
  });
}

function stripMeta_(obj) {
  const out = {};
  Object.keys(obj).forEach(function (k) {
    if (k !== "_row") out[k] = obj[k];
  });
  return out;
}

function readConfigMap_(configSheet) {
  const rows = readRows_(configSheet, CONFIG_HEADERS);
  const out = {};
  rows.forEach(function (r) {
    if (!r.key || ALLOWED_CONFIG_KEYS.indexOf(r.key) === -1) return;
    try { out[r.key] = JSON.parse(r.valueJson); } catch (_) {}
  });
  return out;
}

function writeConfigKey_(configSheet, key, value) {
  const rows = readRows_(configSheet, CONFIG_HEADERS);
  const existing = rows.find(function (r) { return r.key === key; });
  const payload = [key, JSON.stringify(value), nowWat_()];
  if (existing) {
    configSheet.getRange(existing._row, 1, 1, CONFIG_HEADERS.length).setValues([payload]);
  } else {
    configSheet.appendRow(payload);
  }
}

function makeRefId_() {
  const year = Utilities.formatDate(new Date(), "Africa/Lagos", "yyyy");
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid());
  const num = (((digest[0] & 0xff) << 8) | (digest[1] & 0xff)) % 9000 + 1000;
  return "RDG-" + year + "-" + num;
}

function requireAdmin_(cache, token) {
  if (!token) return false;
  return cache.get("adm_sess_" + sha256Hex_(String(token))) === "1";
}

function getCustomerSession_(cache, token) {
  if (!token) return null;
  const raw = cache.get("cust_sess_" + sha256Hex_(String(token)));
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (_) { return null; }
}

function notifyAdmin_(subject, body) {
  try {
    MailApp.sendEmail({ to: ADMIN_EMAIL, subject: subject, body: body });
  } catch (_) {}
}

function doGet() {
  return json_({ ok: true, service: "ramadan-digital-backend", time: nowWat_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const action = String(data.action || "");
    const cache = CacheService.getScriptCache();

    // ---------- PUBLIC CONFIG ----------
    if (action === "get_public_config") {
      const sheets = ensureSheets_();
      const config = readConfigMap_(sheets.config);
      return json_({ ok: true, config: config });
    }

    // ---------- CREATE REQUEST (ORDER) ----------
    if (action === "create_request") {
      const sheets = ensureSheets_();
      const reqIn = data.request || {};
      const phone = normPhone_(reqIn.phone);
      const service = safeText_(reqIn.service, 160);
      if (phone.length < 10 || !service) {
        return json_({ ok: false, error: "Valid phone number and service are required." });
      }

      const custSess = getCustomerSession_(cache, data.customerToken);
      const amt = Math.max(0, Math.round(Number(reqIn.amount) || 0));
      const config = readConfigMap_(sheets.config);
      const opayBank = (config.settings && config.settings.opayBank) ? String(config.settings.opayBank) : "OPay";

      let id = makeRefId_();
      const existingIds = new Set(readRows_(sheets.requests, REQUEST_HEADERS).map(function (r) { return r.id; }));
      if (existingIds.has(id)) id = id + "-" + String(Date.now()).slice(-2);

      const req = {
        id: id,
        date: nowWat_(),
        customer: safeText_(reqIn.customer || (custSess ? custSess.name : "Walk-in Customer"), 100),
        customerId: custSess ? safeText_(custSess.id, 40) : "",
        customerEmail: custSess ? safeText_(custSess.email, 120) : "",
        phone: "'" + phone,
        category: safeText_(reqIn.category || "General", 60),
        service: service,
        amount: amt,
        status: "Pending",
        paymentStatus: amt > 0 ? "Unpaid" : "N/A",
        paymentMethod: amt > 0 ? safeText_(opayBank, 40) : "",
        paymentRef: "",
        paymentDate: "",
        details: safeText_(reqIn.details || "", 800),
        notes: ""
      };

      const row = REQUEST_HEADERS.map(function (h) { return req[h]; });
      sheets.requests.appendRow(row);

      notifyAdmin_(
        "New Order: " + req.id + " (" + req.category + ")",
        "New request received on Ramadan Digital:\n\n" +
        "Ref ID: " + req.id + "\n" +
        "Customer: " + unquoteCell_(req.customer) + "\n" +
        "Phone: " + phone + "\n" +
        "Service: " + unquoteCell_(req.service) + "\n" +
        "Amount: NGN " + amt.toLocaleString() + "\n" +
        "Details: " + unquoteCell_(req.details)
      );

      req.phone = phone;
      req.customer = unquoteCell_(req.customer);
      req.service = unquoteCell_(req.service);
      req.details = unquoteCell_(req.details);
      req.category = unquoteCell_(req.category);
      return json_({ ok: true, request: req });
    }

    // ---------- SUBMIT MANUAL OPAY PAYMENT ----------
    if (action === "submit_payment") {
      const sheets = ensureSheets_();
      const id = String(data.id || "").trim().toUpperCase();
      const phone = normPhone_(data.phone);
      const paymentRef = safeText_(data.paymentRef, 160);
      if (!id || !paymentRef) {
        return json_({ ok: false, error: "Request ID and sender name/reference are required." });
      }
      const rows = readRows_(sheets.requests, REQUEST_HEADERS);
      const match = rows.find(function (r) {
        return String(r.id).toUpperCase() === id && (!phone || normPhone_(r.phone) === phone);
      });
      if (!match) return json_({ ok: false, error: "Order not found. Check your Reference ID and phone number." });
      if (match.amount <= 0) return json_({ ok: false, error: "This enquiry does not require payment." });
      if (match.paymentStatus === "Verified") return json_({ ok: false, error: "Payment is already verified." });

      const pDate = nowWat_();
      const pStatus = "Awaiting Verification";
      const colPStatus = REQUEST_HEADERS.indexOf("paymentStatus") + 1;
      const colPRef = REQUEST_HEADERS.indexOf("paymentRef") + 1;
      const colPDate = REQUEST_HEADERS.indexOf("paymentDate") + 1;
      sheets.requests.getRange(match._row, colPStatus).setValue(pStatus);
      sheets.requests.getRange(match._row, colPRef).setValue(paymentRef);
      sheets.requests.getRange(match._row, colPDate).setValue(pDate);

      notifyAdmin_(
        "OPay Transfer Alert: " + match.id,
        "A customer reported sending payment:\n\n" +
        "Ref ID: " + match.id + "\n" +
        "Customer: " + match.customer + " (" + match.phone + ")\n" +
        "Amount: NGN " + Number(match.amount).toLocaleString() + "\n" +
        "Sender / Ref: " + unquoteCell_(paymentRef) + "\n\n" +
        "Open your Admin Dashboard to verify and complete the order."
      );

      const updated = stripMeta_(match);
      updated.paymentStatus = pStatus;
      updated.paymentRef = unquoteCell_(paymentRef);
      updated.paymentDate = pDate;
      return json_({ ok: true, request: updated });
    }

    // ---------- TRACK ORDER (EXACT REF OR PHONE) ----------
    if (action === "track_requests") {
      const sheets = ensureSheets_();
      const rawQ = String(data.query || "").trim();
      const qLower = rawQ.toLowerCase().replace(/\s+/g, "");
      const qPhone = normPhone_(rawQ);
      if (!qLower) return json_({ ok: true, requests: [] });

      const rows = readRows_(sheets.requests, REQUEST_HEADERS);
      const matches = rows.filter(function (r) {
        const idMatch = String(r.id).toLowerCase() === qLower;
        const phoneMatch = qPhone.length >= 10 && normPhone_(r.phone) === qPhone;
        return idMatch || phoneMatch;
      }).map(stripMeta_).reverse();

      return json_({ ok: true, requests: matches });
    }

    // ---------- CUSTOMER AUTH ----------
    if (action === "customer_signup") {
      const sheets = ensureSheets_();
      const name = safeText_(data.name, 80);
      const email = String(data.email || "").trim().toLowerCase();
      const pw = String(data.password || "");
      const phone = normPhone_(data.phone || "");
      if (!name || email.indexOf("@") === -1 || pw.length < 6) {
        return json_({ ok: false, error: "Provide a valid name, email, and 6+ character password." });
      }
      const rows = readRows_(sheets.customers, CUSTOMER_HEADERS);
      if (rows.some(function (c) { return String(c.email).toLowerCase() === email; })) {
        return json_({ ok: false, error: "An account with this email already exists. Please log in." });
      }
      const id = "c" + Date.now();
      const salt = makeSalt_();
      const hash = hashPassword_(salt, pw);
      const createdAt = nowWat_();
      sheets.customers.appendRow([id, name, email, phone ? "'" + phone : "", salt, hash, createdAt]);

      const token = Utilities.getUuid() + "-" + Utilities.getUuid();
      const pubUser = { id: id, name: unquoteCell_(name), email: email, phone: phone, createdAt: createdAt };
      cache.put("cust_sess_" + sha256Hex_(token), JSON.stringify(pubUser), CUST_SESSION_TTL);
      return json_({ ok: true, customer: pubUser, token: token });
    }

    if (action === "customer_login") {
      const sheets = ensureSheets_();
      const email = String(data.email || "").trim().toLowerCase();
      const pw = String(data.password || "");
      const rows = readRows_(sheets.customers, CUSTOMER_HEADERS);
      const cust = rows.find(function (c) { return String(c.email).toLowerCase() === email; });
      if (!cust || !safeEq_(hashPassword_(cust.salt, pw), String(cust.passwordHash))) {
        return json_({ ok: false, error: "Incorrect email or password." });
      }
      const pubUser = {
        id: cust.id, name: cust.name, email: cust.email,
        phone: normPhone_(cust.phone), createdAt: cust.createdAt
      };
      const token = Utilities.getUuid() + "-" + Utilities.getUuid();
      cache.put("cust_sess_" + sha256Hex_(token), JSON.stringify(pubUser), CUST_SESSION_TTL);
      return json_({ ok: true, customer: pubUser, token: token });
    }

    if (action === "customer_me") {
      const cust = getCustomerSession_(cache, data.customerToken);
      if (!cust) return json_({ ok: false });
      const sheets = ensureSheets_();
      const orders = readRows_(sheets.requests, REQUEST_HEADERS).filter(function (r) {
        return r.customerId === cust.id || String(r.customerEmail).toLowerCase() === cust.email;
      }).map(stripMeta_).reverse();
      return json_({ ok: true, customer: cust, orders: orders });
    }

    if (action === "customer_update_profile") {
      const cust = getCustomerSession_(cache, data.customerToken);
      if (!cust) return json_({ ok: false, error: "Please log in again." });
      const sheets = ensureSheets_();
      const rows = readRows_(sheets.customers, CUSTOMER_HEADERS);
      const rowObj = rows.find(function (c) { return c.id === cust.id; });
      if (!rowObj) return json_({ ok: false, error: "Account not found." });
      const name = safeText_(data.name || cust.name, 80);
      const phone = normPhone_(data.phone || "");
      sheets.customers.getRange(rowObj._row, 2).setValue(name);
      sheets.customers.getRange(rowObj._row, 4).setValue(phone ? "'" + phone : "");
      const updated = { id: cust.id, name: unquoteCell_(name), email: cust.email, phone: phone, createdAt: cust.createdAt };
      cache.put("cust_sess_" + sha256Hex_(String(data.customerToken)), JSON.stringify(updated), CUST_SESSION_TTL);
      return json_({ ok: true, customer: updated });
    }

    if (action === "customer_logout") {
      if (data.customerToken) cache.remove("cust_sess_" + sha256Hex_(String(data.customerToken)));
      return json_({ ok: true });
    }

    // ---------- ADMIN EMAIL + 6-DIGIT OTP AUTH ----------
    if (action === "request_otp") {
      const email = String(data.email || "").trim().toLowerCase();
      if (email !== ADMIN_EMAIL) {
        return json_({ ok: false, error: "Access denied. Only the authorized admin email is allowed." });
      }
      if (cache.get("otp_cooldown")) {
        return json_({ ok: false, error: "Please wait 60 seconds before requesting another OTP." });
      }
      const otp = generateOtp_();
      const salt = makeSalt_();
      const record = {
        salt: salt,
        hash: sha256Hex_(salt + ":" + otp),
        expiresAt: Date.now() + OTP_TTL_SEC * 1000
      };
      cache.put("otp_record", JSON.stringify(record), OTP_TTL_SEC);
      cache.put("otp_attempts", "0", OTP_TTL_SEC);
      cache.put("otp_cooldown", "1", OTP_COOLDOWN_SEC);

      MailApp.sendEmail({
        to: ADMIN_EMAIL,
        subject: "Ramadan Digital Admin Login OTP",
        body:
          "Your Admin Login OTP code is: " + otp + "\n\n" +
          "This code expires in 10 minutes.\n" +
          "If you did not request this sign-in, you can safely ignore this email."
      });
      return json_({ ok: true, message: "A 6-digit OTP has been sent to " + ADMIN_EMAIL });
    }

    if (action === "verify_otp") {
      const email = String(data.email || "").trim().toLowerCase();
      const otp = String(data.otp || "").replace(/\D/g, "");
      if (email !== ADMIN_EMAIL) {
        return json_({ ok: false, error: "Unauthorized email address." });
      }
      if (otp.length !== 6) {
        return json_({ ok: false, error: "Enter the 6-digit OTP code from your email." });
      }
      const raw = cache.get("otp_record");
      if (!raw) {
        return json_({ ok: false, error: "OTP expired or not requested. Request a new code." });
      }
      const attempts = Number(cache.get("otp_attempts") || "0");
      if (attempts >= MAX_OTP_ATTEMPTS) {
        cache.remove("otp_record");
        cache.remove("otp_attempts");
        return json_({ ok: false, error: "Too many wrong attempts. Request a new OTP." });
      }
      const rec = JSON.parse(raw);
      if (Date.now() > rec.expiresAt) {
        cache.remove("otp_record");
        return json_({ ok: false, error: "OTP expired. Please request a new code." });
      }
      if (!safeEq_(rec.hash, sha256Hex_(rec.salt + ":" + otp))) {
        const next = attempts + 1;
        cache.put("otp_attempts", String(next), OTP_TTL_SEC);
        const left = MAX_OTP_ATTEMPTS - next;
        return json_({
          ok: false,
          error: left > 0
            ? "Incorrect OTP. " + left + " attempt(s) remaining."
            : "Too many wrong attempts. Request a new OTP."
        });
      }
      cache.remove("otp_record");
      cache.remove("otp_attempts");

      const token = Utilities.getUuid() + "-" + Utilities.getUuid();
      cache.put("adm_sess_" + sha256Hex_(token), "1", ADMIN_SESSION_TTL);
      return json_({ ok: true, token: token, expiresIn: ADMIN_SESSION_TTL });
    }

    if (action === "verify_session") {
      return json_({ ok: requireAdmin_(cache, data.token) });
    }

    if (action === "logout") {
      if (data.token) cache.remove("adm_sess_" + sha256Hex_(String(data.token)));
      return json_({ ok: true });
    }

    // ---------- ADMIN-ONLY ENDPOINTS ----------
    if (action.indexOf("admin_") === 0) {
      if (!requireAdmin_(cache, data.token)) {
        return json_({ ok: false, authExpired: true, error: "Admin session expired. Sign in again with OTP." });
      }
      const sheets = ensureSheets_();

      if (action === "admin_get_data") {
        const requests = readRows_(sheets.requests, REQUEST_HEADERS).map(stripMeta_).reverse();
        const customers = readRows_(sheets.customers, CUSTOMER_HEADERS).map(function (c) {
          return { id: c.id, name: c.name, email: c.email, phone: normPhone_(c.phone), createdAt: c.createdAt };
        }).reverse();
        const config = readConfigMap_(sheets.config);
        return json_({ ok: true, requests: requests, customers: customers, config: config });
      }

      if (action === "admin_update_request") {
        const id = String(data.id || "").trim();
        const rows = readRows_(sheets.requests, REQUEST_HEADERS);
        const match = rows.find(function (r) { return r.id === id; });
        if (!match) return json_({ ok: false, error: "Request not found." });

        const patch = data.patch || {};
        if (patch.status != null) {
          sheets.requests.getRange(match._row, REQUEST_HEADERS.indexOf("status") + 1).setValue(safeText_(patch.status, 30));
        }
        if (patch.paymentStatus != null) {
          sheets.requests.getRange(match._row, REQUEST_HEADERS.indexOf("paymentStatus") + 1).setValue(safeText_(patch.paymentStatus, 40));
        }
        if (patch.notes != null) {
          sheets.requests.getRange(match._row, REQUEST_HEADERS.indexOf("notes") + 1).setValue(safeText_(patch.notes, 600));
        }
        return json_({ ok: true });
      }

      if (action === "admin_delete_request") {
        const id = String(data.id || "").trim();
        const rows = readRows_(sheets.requests, REQUEST_HEADERS);
        const match = rows.find(function (r) { return r.id === id; });
        if (match) sheets.requests.deleteRow(match._row);
        return json_({ ok: true });
      }

      if (action === "admin_save_config") {
        const key = String(data.key || "");
        if (ALLOWED_CONFIG_KEYS.indexOf(key) === -1) {
          return json_({ ok: false, error: "Invalid config key." });
        }
        writeConfigKey_(sheets.config, key, data.value);
        return json_({ ok: true });
      }

      if (action === "admin_delete_customer") {
        const id = String(data.id || "").trim();
        const rows = readRows_(sheets.customers, CUSTOMER_HEADERS);
        const match = rows.find(function (c) { return c.id === id; });
        if (match) sheets.customers.deleteRow(match._row);
        return json_({ ok: true });
      }

      return json_({ ok: false, error: "Unknown admin action." });
    }

    return json_({ ok: false, error: "Unknown action." });
  } catch (err) {
    return json_({ ok: false, error: "Backend error: " + String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
