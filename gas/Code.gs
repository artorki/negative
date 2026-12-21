/**
 * NEGATIVE («نگاتیو») — Production Google Apps Script Backend
 * Storage: Google Sheets | Concurrency: LockService | Auth: Salted Iterated SHA-256 + Session Tokens
 * Currency Policy: Integer Toman (IRT), Half-Up Rounding
 *
 * Setup:
 * 1. Create a Google Sheet -> Extensions -> Apps Script -> paste this file as Code.gs.
 * 2. Optional: Set Script Properties ADMIN_EMAIL and ADMIN_PASSWORD (otherwise defaults are generated & logged).
 * 3. Run setupDatabase() once from the Apps Script editor and authorize permissions.
 * 4. Deploy -> New deployment -> Web app -> Execute as: Me | Who has access: Anyone.
 * 5. Copy the Web App URL into config.js on GitHub Pages.
 */

const SESSION_TTL_HOURS = 168; // 7 days
const HASH_ITERATIONS = 1500;
const VALID_PROGRAM_STATUSES = [
  "upcoming", "reservation_open", "sold_out",
  "reservation_closed", "cancelled", "completed"
];
const VALID_DISCOUNT_STATUSES = ["active", "inactive", "archived"];
const VALID_APP_METHODS = ["manual_code", "automatic"];
const VALID_DISCOUNT_TYPES = ["percentage", "fixed"];

const SHEETS_SCHEMA = {
  Config: ["key", "value"],
  Users: ["id", "name", "email", "password_hash", "role", "created_at"],
  Sessions: ["token", "user_id", "expires_at", "created_at"],
  PasswordResets: ["email", "code", "expires_at", "used"],
  Programs: [
    "id", "issue_number", "phase", "status", "featured",
    "seat_price", "max_seats_per_user", "film_json", "discussion_json", "event_json", "policy_json"
  ],
  Seats: ["program_id", "code", "row_label", "seat_number", "state"],
  Reservations: [
    "id", "booking_code", "program_id", "user_id", "seat_codes_json",
    "subtotal_amount", "discount_amount", "final_amount", "applied_discounts_json",
    "payment_status", "status", "created_at"
  ],
  AudienceGroups: ["id", "name", "slug", "description", "created_at"],
  UserGroupMemberships: ["user_id", "group_id", "assigned_by", "assigned_at"],
  Discounts: [
    "id", "title", "description", "status", "application_method", "code",
    "discount_type", "discount_value", "max_discount_amount",
    "program_scope_type", "program_ids_json", "condition_logic", "stacking_policy",
    "starts_at", "expires_at", "max_total_uses", "max_uses_per_user",
    "rules_json", "created_at", "updated_at"
  ],
  DiscountRedemptions: [
    "id", "discount_id", "reservation_id", "booking_code", "user_id",
    "user_email", "user_name", "program_id", "discount_title_snapshot",
    "discount_code_snapshot", "rule_summary_snapshot", "subtotal_amount",
    "discount_amount", "final_amount", "status", "created_at"
  ]
};

/* ============================================================================
   01. DATABASE INITIALIZATION (RUN ONCE FROM APPS SCRIPT EDITOR)
   ============================================================================ */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS_SCHEMA).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      const headers = SHEETS_SCHEMA[name];
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    }
  });

  const now = new Date().toISOString();

  // Seed Config if empty
  const cfgSh = ss.getSheetByName("Config");
  if (cfgSh.getLastRow() <= 1) {
    const defaultSocials = [
      { id: "instagram", name: "اینستاگرام", handle: "@negative.cinema", url: "https://instagram.com", note: "اطلاع‌رسانی اکران‌ها و لحظات دورهمی" },
      { id: "telegram", name: "تلگرام", handle: "t.me/negative_cinema", url: "https://t.me", note: "یادداشت‌های تکمیلی پیش و پس از گفتگو" },
      { id: "letterboxd", name: "لترباکسد", handle: "letterboxd.com/negative", url: "https://letterboxd.com", note: "فهرست فیلم‌های اکران‌شده در فصل‌های نگاتیو" }
    ];
    cfgSh.appendRow(["site_title", "نگاتیو | NEGATIVE"]);
    cfgSh.appendRow(["currency", "IRT"]);
    cfgSh.appendRow(["socials_json", JSON.stringify(defaultSocials)]);
  }

  // Seed initial Admin user if Users sheet is empty
  const usersSh = ss.getSheetByName("Users");
  if (usersSh.getLastRow() <= 1) {
    const props = PropertiesService.getScriptProperties();
    const adminEmail = (props.getProperty("ADMIN_EMAIL") || "admin@negative.ir").trim().toLowerCase();
    let adminPass = props.getProperty("ADMIN_PASSWORD");
    if (!adminPass) {
      adminPass = "Neg@" + Utilities.getUuid().slice(0, 8);
      props.setProperty("ADMIN_INITIAL_PASSWORD_LOG", adminPass);
    }
    const adminId = "usr_" + Utilities.getUuid().slice(0, 8);
    usersSh.appendRow([adminId, "مدیر نگاتیو", adminEmail, hashPassword_(adminPass), "admin", now]);
    Logger.log("NEGATIVE Admin created -> Email: " + adminEmail + " | Password: " + adminPass);
  }

  // Seed default Audience Groups if empty
  const grpSh = ss.getSheetByName("AudienceGroups");
  if (grpSh.getLastRow() <= 1) {
    [
      ["grp_student", "دانشجو", "student", "مخاطبان دارای کارت دانشجویی معتبر", now],
      ["grp_vip", "اعضای ویژه (VIP)", "vip", "مهمانان و حامیان ویژه نگاتیو", now],
      ["grp_member", "عضو باشگاه نگاتیو", "member", "اعضای ثابت دورهمی‌های فصلی", now],
      ["grp_partner", "همکار فرهنگی", "partner", "مجموعه‌ها و همکاران فرهنگی", now],
      ["grp_staff", "تیم اجرایی", "staff", "اعضای تیم برگزاری و میزبانی", now]
    ].forEach(function (row) { grpSh.appendRow(row); });
  }

  // Seed one initial program + 40-seat hall if Programs sheet is empty
  const progSh = ss.getSheetByName("Programs");
  if (progSh.getLastRow() <= 1) {
    const film = {
      titleFa: "روزهای بی‌نقص",
      titleEn: "Perfect Days",
      director: "ویم وندرس (Wim Wenders)",
      cast: ["کوجی یاکوشو", "توکیو اموتو", "آریسا ناکانو"],
      year: 2023,
      ratingValue: "7.9 / 10",
      ratingSource: "IMDb",
      poster: "assets/poster_perfect_days.webp",
      synopsis: "هیرایاما با رضایت و آرامشی کم‌نظیر زندگی ساده‌ای را به‌عنوان نظافتچی سرویس‌های بهداشتی عمومی توکیو سپری می‌کند. بیرون از ساعات منظم کار، جهان او از نوارهای کاست، کتاب‌های دست‌دوم و عکاسی از سایه‌روشن درختان ساخته شده است."
    };
    const discussion = {
      theme: "معناجویی در روزمرگی، تنهایی خودخواسته و سکوت در کلان‌شهر",
      guests: [
        { monogram: "م.ر", name: "متخصص روان‌پزشکی مهمان", specialty: "روان‌پزشک و روان‌درمانگر", bio: "بررسی مرز میان انزوای آسیب‌زا و تنهایی ترمیم‌گر." },
        { monogram: "م.ج", name: "پژوهشگر جامعه‌شناسی مهمان", specialty: "جامعه‌شناسی شهری", bio: "خوانش ریتم زیست شهری و آیین‌های کوچک روزمره." }
      ]
    };
    const ev = {
      dateFa: "پنج‌شنبه ۱۱ دی ۱۴۰۵",
      timeFa: "۱۸:۳۰ تا ۲۱:۳۰",
      venueName: "سالن نمایش مستقل نگاتیو",
      address: "نشانی سالن را از پنل مدیریت یا شیت Programs ویرایش کنید"
    };
    const policy = {
      maxSeatsPerUser: 2,
      holdMinutes: 5,
      policyNote: "حداکثر ۲ صندلی برای هر حساب کاربری؛ نهایی‌سازی و کنترل ظرفیت به‌صورت مستقیم در سرور انجام می‌شود."
    };
    progSh.appendRow([
      "prog-014", "۰۱۴", "upcoming", "reservation_open", "true",
      250000, 2, JSON.stringify(film), JSON.stringify(discussion), JSON.stringify(ev), JSON.stringify(policy)
    ]);
    createDefaultSeatsForProgram_(ss, "prog-014", ["A1", "A8", "E1", "E8"]);
  }

  SpreadsheetApp.flush();
  Logger.log("NEGATIVE database setup completed successfully.");
}

function createDefaultSeatsForProgram_(ss, programId, unavailableCodes) {
  const seatsSh = ss.getSheetByName("Seats");
  const rows = ["A", "B", "C", "D", "E"];
  const unavail = unavailableCodes || [];
  const batch = [];
  rows.forEach(function (r) {
    for (let n = 1; n <= 8; n++) {
      const code = r + n;
      batch.push([programId, code, r, n, unavail.indexOf(code) !== -1 ? "unavailable" : "available"]);
    }
  });
  seatsSh.getRange(seatsSh.getLastRow() + 1, 1, batch.length, 5).setValues(batch);
}

/* ============================================================================
   02. HTTP ENTRYPOINTS (CORS-SAFE FOR GITHUB PAGES)
   ============================================================================ */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || "health";
    if (action === "health") {
      return jsonOut_({ ok: true, status: "ok", service: "negative-gas", timestamp: new Date().toISOString() });
    }
    if (action === "bootstrap") {
      return jsonOut_(handleBootstrap_(e.parameter.token || ""));
    }
    if (action === "program") {
      return jsonOut_(handleGetProgram_(e.parameter.programId || ""));
    }
    return jsonOut_({ ok: false, error: "اکشن GET نامعتبر است." });
  } catch (err) {
    return jsonOut_({ ok: false, error: "خطای سرور: " + err.message });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const req = JSON.parse(raw);
    const action = String(req.action || "");
    const token = String(req.token || "");

    // Public read/auth actions
    if (action === "bootstrap") return jsonOut_(handleBootstrap_(token));
    if (action === "register") return jsonOut_(handleRegister_(req));
    if (action === "login") return jsonOut_(handleLogin_(req));
    if (action === "logout") return jsonOut_(handleLogout_(token));
    if (action === "requestPasswordReset") return jsonOut_(handleRequestPasswordReset_(req));
    if (action === "pricingPreview") return jsonOut_(handlePricingPreview_(req, token));

    // Authenticated user actions
    if (action === "reserveSeats") return jsonOut_(handleReserveSeatsAtomic_(req, token));
    if (action === "cancelReservation") return jsonOut_(handleCancelReservationAtomic_(req, token));

    // Admin-only RBAC actions
    if (action === "adminGetOverview") return jsonOut_(handleAdminOverview_(token));
    if (action === "adminUpdateProgramStatus") return jsonOut_(handleAdminUpdateProgramStatus_(req, token));
    if (action === "adminCreateProgram") return jsonOut_(handleAdminCreateProgram_(req, token));
    if (action === "adminSaveGroup") return jsonOut_(handleAdminSaveGroup_(req, token));
    if (action === "adminDeleteGroup") return jsonOut_(handleAdminDeleteGroup_(req, token));
    if (action === "adminAssignUserGroups") return jsonOut_(handleAdminAssignUserGroups_(req, token));
    if (action === "adminSaveDiscount") return jsonOut_(handleAdminSaveDiscount_(req, token));
    if (action === "adminUpdateDiscountStatus") return jsonOut_(handleAdminUpdateDiscountStatus_(req, token));

    return jsonOut_({ ok: false, error: "اکشن ارسالی پشتیبانی نمی‌شود: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: "خطا در پردازش درخواست: " + err.message });
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================================
   03. CRYPTO & SHEET HELPERS
   ============================================================================ */
function sha256Hex_(input) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    const v = b < 0 ? b + 256 : b;
    return (v < 16 ? "0" : "") + v.toString(16);
  }).join("");
}

function hashPassword_(password, existingSalt) {
  const salt = existingSalt || Utilities.getUuid().replace(/-/g, "");
  let digest = salt + ":" + password;
  for (let i = 0; i < HASH_ITERATIONS; i++) {
    digest = sha256Hex_(digest + ":" + salt);
  }
  return salt + ":" + digest;
}

function verifyPassword_(password, stored) {
  if (!stored || stored.indexOf(":") === -1) return false;
  const parts = stored.split(":");
  const expected = hashPassword_(password, parts[0]);
  if (expected.length !== stored.length) return false;
  let diff = 0;
  for (let i = 0; i < expected.length; i++) {
    diff |= expected.charCodeAt(i) ^ stored.charCodeAt(i);
  }
  return diff === 0;
}

function roundToman_(value) {
  return Math.floor(Number(value) + 0.5);
}

function readSheetObjects_(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() <= 1) return [];
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    const obj = { _row: i + 1 };
    for (let j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }
    rows.push(obj);
  }
  return rows;
}

function safeJsonParse_(val, fallback) {
  try {
    if (val === "" || val === null || val === undefined) return fallback;
    return JSON.parse(String(val));
  } catch (_) {
    return fallback;
  }
}

function getCurrentUser_(ss, token) {
  if (!token) return null;
  const sessions = readSheetObjects_(ss, "Sessions");
  const now = Date.now();
  const sess = sessions.find(function (s) {
    return String(s.token) === String(token) && Date.parse(String(s.expires_at)) > now;
  });
  if (!sess) return null;
  const users = readSheetObjects_(ss, "Users");
  const u = users.find(function (x) { return String(x.id) === String(sess.user_id); });
  if (!u) return null;
  const memberships = readSheetObjects_(ss, "UserGroupMemberships").filter(function (m) {
    return String(m.user_id) === String(u.id);
  });
  const groupsMap = {};
  readSheetObjects_(ss, "AudienceGroups").forEach(function (g) { groupsMap[String(g.id)] = g; });
  return {
    id: String(u.id),
    name: String(u.name),
    email: String(u.email),
    role: String(u.role),
    groupIds: memberships.map(function (m) { return String(m.group_id); }),
    groups: memberships.map(function (m) {
      const g = groupsMap[String(m.group_id)];
      return g ? { id: String(g.id), name: String(g.name), slug: String(g.slug) } : null;
    }).filter(Boolean)
  };
}

function requireAdmin_(ss, token) {
  const user = getCurrentUser_(ss, token);
  if (!user || user.role !== "admin") return null;
  return user;
}

/* ============================================================================
   04. BOOTSTRAP, PROGRAMS & AUTH HANDLERS
   ============================================================================ */
function serializeProgram_(p, allSeats) {
  const seats = allSeats
    .filter(function (s) { return String(s.program_id) === String(p.id); })
    .map(function (s) {
      return { code: String(s.code), row: String(s.row_label), number: Number(s.seat_number), state: String(s.state) };
    });
  return {
    id: String(p.id),
    issueNumber: String(p.issue_number),
    phase: String(p.phase),
    status: String(p.status),
    featured: String(p.featured) === "true" || p.featured === true,
    seatPrice: Number(p.seat_price) || 250000,
    film: safeJsonParse_(p.film_json, {}),
    discussion: safeJsonParse_(p.discussion_json, { theme: "", guests: [] }),
    event: safeJsonParse_(p.event_json, {}),
    policy: safeJsonParse_(p.policy_json, { maxSeatsPerUser: Number(p.max_seats_per_user) || 2, holdMinutes: 5, policyNote: "" }),
    seats: seats
  };
}

function handleBootstrap_(token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const user = getCurrentUser_(ss, token);
  const allSeats = readSheetObjects_(ss, "Seats");
  const programs = readSheetObjects_(ss, "Programs").map(function (p) { return serializeProgram_(p, allSeats); });
  const cfgRows = readSheetObjects_(ss, "Config");
  const cfg = {};
  cfgRows.forEach(function (r) { cfg[String(r.key)] = r.value; });

  let myReservations = [];
  if (user) {
    const progTitleMap = {};
    const progDateMap = {};
    programs.forEach(function (p) {
      progTitleMap[p.id] = p.film.titleFa || p.id;
      progDateMap[p.id] = p.event.dateFa || "";
    });
    myReservations = readSheetObjects_(ss, "Reservations")
      .filter(function (r) { return String(r.user_id) === user.id && String(r.status) === "confirmed"; })
      .reverse()
      .map(function (r) {
        return {
          code: String(r.booking_code),
          programId: String(r.program_id),
          programTitle: progTitleMap[String(r.program_id)] || String(r.program_id),
          dateFa: progDateMap[String(r.program_id)] || "",
          seatCodes: safeJsonParse_(r.seat_codes_json, []),
          subtotal: Number(r.subtotal_amount) || 0,
          discountAmount: Number(r.discount_amount) || 0,
          finalAmount: Number(r.final_amount) || 0,
          appliedDiscounts: safeJsonParse_(r.applied_discounts_json, []),
          paymentStatus: String(r.payment_status),
          createdAt: String(r.created_at)
        };
      });
  }

  return {
    ok: true,
    user: user,
    programs: programs,
    reservations: myReservations,
    socials: safeJsonParse_(cfg.socials_json, [])
  };
}

function handleGetProgram_(programId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const p = readSheetObjects_(ss, "Programs").find(function (x) { return String(x.id) === String(programId); });
  if (!p) return { ok: false, error: "برنامه یافت نشد." };
  const allSeats = readSheetObjects_(ss, "Seats");
  return { ok: true, program: serializeProgram_(p, allSeats) };
}

function handleRegister_(req) {
  const name = String(req.name || "").trim();
  const email = String(req.email || "").trim().toLowerCase();
  const password = String(req.password || "");
  if (name.length < 2 || email.indexOf("@") === -1 || password.length < 8) {
    return { ok: false, error: "نام، ایمیل یا رمز عبور (حداقل ۸ کاراکتر) نامعتبر است." };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const users = readSheetObjects_(ss, "Users");
    if (users.some(function (u) { return String(u.email).toLowerCase() === email; })) {
      return { ok: false, error: "این ایمیل قبلاً ثبت شده است." };
    }
    const uid = "usr_" + Utilities.getUuid().slice(0, 8);
    const now = new Date().toISOString();
    ss.getSheetByName("Users").appendRow([uid, name, email, hashPassword_(password), "audience", now]);

    const token = Utilities.getUuid() + "-" + Utilities.getUuid();
    const exp = new Date(Date.now() + SESSION_TTL_HOURS * 3600 * 1000).toISOString();
    ss.getSheetByName("Sessions").appendRow([token, uid, exp, now]);
    SpreadsheetApp.flush();

    return {
      ok: true,
      token: token,
      user: { id: uid, name: name, email: email, role: "audience", groupIds: [], groups: [] }
    };
  } finally {
    lock.releaseLock();
  }
}

function handleLogin_(req) {
  const email = String(req.email || "").trim().toLowerCase();
  const password = String(req.password || "");
  const requireAdminTab = Boolean(req.requireAdmin);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const users = readSheetObjects_(ss, "Users");
  const u = users.find(function (x) { return String(x.email).toLowerCase() === email; });
  if (!u || !verifyPassword_(password, String(u.password_hash))) {
    return { ok: false, error: "ایمیل یا رمز عبور نادرست است." };
  }
  if (requireAdminTab && String(u.role) !== "admin") {
    return { ok: false, error: "دسترسی مدیریتی برای این حساب فعال نیست." };
  }
  const token = Utilities.getUuid() + "-" + Utilities.getUuid();
  const now = new Date().toISOString();
  const exp = new Date(Date.now() + SESSION_TTL_HOURS * 3600 * 1000).toISOString();
  ss.getSheetByName("Sessions").appendRow([token, String(u.id), exp, now]);
  SpreadsheetApp.flush();

  const fullUser = getCurrentUser_(ss, token);
  return { ok: true, token: token, user: fullUser };
}

function handleLogout_(token) {
  if (!token) return { ok: true };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("Sessions");
  const rows = readSheetObjects_(ss, "Sessions");
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i].token) === String(token)) {
      sh.deleteRow(rows[i]._row);
    }
  }
  return { ok: true };
}

function handleRequestPasswordReset_(req) {
  const email = String(req.email || "").trim().toLowerCase();
  if (!email || email.indexOf("@") === -1) return { ok: false, error: "ایمیل نامعتبر است." };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const u = readSheetObjects_(ss, "Users").find(function (x) { return String(x.email).toLowerCase() === email; });
  if (u) {
    const code = String(Math.floor(100000 + Math.random() * 900000));
    const exp = new Date(Date.now() + 30 * 60 * 1000).toISOString();
    ss.getSheetByName("PasswordResets").appendRow([email, code, exp, "false"]);
    try {
      MailApp.sendEmail(email, "کد بازیابی حساب نگاتیو (NEGATIVE)", "کد بازیابی شما: " + code + "\nاین کد تا ۳۰ دقیقه معتبر است.");
    } catch (_) {
      // Email quota or permission unavailable; code is still logged in PasswordResets sheet for admin assistance
    }
  }
  return { ok: true, message: "در صورت وجود حساب با این ایمیل، دستورالعمل بازیابی ارسال شد." };
}

/* ============================================================================
   05. SERVER-SIDE RULE-BASED DISCOUNT ENGINE (INTEGER TOMAN, HALF-UP)
   ============================================================================ */
function parseDiscountRow_(r) {
  return {
    id: String(r.id),
    title: String(r.title),
    description: String(r.description || ""),
    status: String(r.status),
    applicationMethod: String(r.application_method),
    code: String(r.code || "").trim().toUpperCase(),
    discountType: String(r.discount_type),
    discountValue: Number(r.discount_value) || 0,
    maxDiscountAmount: r.max_discount_amount !== "" && r.max_discount_amount !== null ? Number(r.max_discount_amount) : null,
    programScopeType: String(r.program_scope_type || "all"),
    programIds: safeJsonParse_(r.program_ids_json, []),
    conditionLogic: String(r.condition_logic || "AND"),
    stackingPolicy: String(r.stacking_policy || "best_only"),
    startsAt: String(r.starts_at || ""),
    expiresAt: String(r.expires_at || ""),
    maxTotalUses: r.max_total_uses !== "" && r.max_total_uses !== null ? Number(r.max_total_uses) : null,
    maxUsesPerUser: r.max_uses_per_user !== "" && r.max_uses_per_user !== null ? Number(r.max_uses_per_user) : null,
    rules: safeJsonParse_(r.rules_json, [])
  };
}

function computeSingleDiscountAmount_(d, subtotal) {
  if (subtotal <= 0) return 0;
  let amt = 0;
  if (d.discountType === "percentage") {
    amt = roundToman_((subtotal * d.discountValue) / 100);
    if (d.maxDiscountAmount !== null && amt > d.maxDiscountAmount) amt = d.maxDiscountAmount;
  } else {
    amt = d.discountValue;
  }
  return Math.max(0, Math.min(subtotal, Math.round(amt)));
}

function evaluateSingleDiscount_(d, programId, user, priorCount, seatCount, subtotal, appliedRedemptions) {
  if (d.status !== "active") {
    return { eligible: false, code: "invalid_code", reason: "کد تخفیف معتبر نیست." };
  }
  const now = Date.now();
  if (d.startsAt) {
    const st = Date.parse(d.startsAt);
    if (!isNaN(st) && now < st) return { eligible: false, code: "expired_code", reason: "بازه زمانی این تخفیف هنوز آغاز نشده است." };
  }
  if (d.expiresAt) {
    const expStr = d.expiresAt.length === 10 ? d.expiresAt + "T23:59:59Z" : d.expiresAt;
    const et = Date.parse(expStr);
    if (!isNaN(et) && now > et) return { eligible: false, code: "expired_code", reason: "مهلت استفاده از این کد تخفیف به پایان رسیده است." };
  }
  if (d.programScopeType === "specific" && d.programIds.indexOf(programId) === -1) {
    return { eligible: false, code: "ineligible_program", reason: "این تخفیف برای این برنامه قابل استفاده نیست." };
  }
  if (d.maxTotalUses !== null) {
    const usedTotal = appliedRedemptions.filter(function (x) { return String(x.discount_id) === d.id; }).length;
    if (usedTotal >= d.maxTotalUses) {
      return { eligible: false, code: "usage_limit_reached", reason: "ظرفیت کل استفاده از این تخفیف تکمیل شده است." };
    }
  }
  if (d.maxUsesPerUser !== null) {
    if (!user) return { eligible: false, code: "auth_required", reason: "برای بررسی سقف استفاده این کد، ورود به حساب کاربری الزامی است." };
    const usedByUser = appliedRedemptions.filter(function (x) {
      return String(x.discount_id) === d.id && String(x.user_id) === user.id;
    }).length;
    if (usedByUser >= d.maxUsesPerUser) {
      return { eligible: false, code: "usage_limit_reached", reason: "سقف استفاده مجاز شما از این تخفیف تکمیل شده است." };
    }
  }

  const rules = (d.rules || []).filter(function (r) { return r.ruleType !== "all_audience"; });
  if (rules.length > 0) {
    const outcomes = [];
    let authNeeded = false;
    let firstCode = null;
    let firstReason = null;

    rules.forEach(function (rule) {
      let ok = true;
      let fCode = null;
      let fReason = null;
      const rt = rule.ruleType;
      const rv = rule.value;

      if (rt === "specific_users") {
        if (!user) {
          ok = false; authNeeded = true; fCode = "auth_required";
          fReason = "برای بررسی واجد شرایط بودن این کد، لطفاً وارد حساب خود شوید.";
        } else {
          const allowed = (Array.isArray(rv) ? rv : []).map(function (e) { return String(e).toLowerCase(); });
          if (allowed.indexOf(user.email.toLowerCase()) === -1) {
            ok = false; fCode = "ineligible_user"; fReason = "حساب کاربری شما واجد شرایط این تخفیف نیست.";
          }
        }
      } else if (rt === "audience_groups") {
        if (!user) {
          ok = false; authNeeded = true; fCode = "auth_required";
          fReason = "برای بررسی عضویت در گروه تخفیف، ورود به حساب کاربری الزامی است.";
        } else {
          const reqGroups = Array.isArray(rv) ? rv.map(String) : [];
          const hasAny = reqGroups.some(function (gid) { return user.groupIds.indexOf(gid) !== -1; });
          if (!hasAny) {
            ok = false; fCode = "ineligible_user"; fReason = "شما عضو گروه مخاطبان مجاز برای این تخفیف نیستید.";
          }
        }
      } else if (rt === "first_reservation") {
        if (rv) {
          if (!user) {
            ok = false; authNeeded = true; fCode = "auth_required";
            fReason = "برای بررسی شرط اولین رزرو، ورود به حساب کاربری الزامی است.";
          } else if (priorCount > 0) {
            ok = false; fCode = "ineligible_user"; fReason = "این تخفیف فقط برای اولین رزرو معتبر است.";
          }
        }
      } else if (rt === "min_prior_reservations") {
        const need = Number(rv) || 0;
        if (need > 0) {
          if (!user) {
            ok = false; authNeeded = true; fCode = "auth_required";
            fReason = "برای بررسی سابقه رزروهای قبلی، ورود به حساب کاربری الزامی است.";
          } else if (priorCount < need) {
            ok = false; fCode = "ineligible_user"; fReason = "این تخفیف نیازمند حداقل " + need + " رزرو معتبر قبلی است.";
          }
        }
      } else if (rt === "min_seats") {
        const need = Number(rv) || 0;
        if (seatCount < need) {
          ok = false; fCode = "min_requirement_not_met"; fReason = "این تخفیف نیازمند انتخاب حداقل " + need + " صندلی است.";
        }
      } else if (rt === "min_subtotal") {
        const need = Number(rv) || 0;
        if (subtotal < need) {
          ok = false; fCode = "min_requirement_not_met"; fReason = "حداقل مبلغ رزرو برای این تخفیف " + need.toLocaleString("en-US") + " تومان است.";
        }
      }

      outcomes.push(ok);
      if (!ok && !firstCode) { firstCode = fCode; firstReason = fReason; }
    });

    const passed = d.conditionLogic === "OR"
      ? outcomes.some(Boolean)
      : outcomes.every(Boolean);

    if (!passed) {
      if (authNeeded && (d.conditionLogic === "AND" || !outcomes.some(Boolean))) {
        return { eligible: false, code: "auth_required", reason: firstReason || "ورود به حساب الزامی است." };
      }
      return { eligible: false, code: firstCode || "ineligible_user", reason: firstReason || "شرایط تخفیف برقرار نیست." };
    }
  }

  return { eligible: true, discount: d, amount: computeSingleDiscountAmount_(d, subtotal) };
}

function evaluatePricingServer_(ss, programId, user, seatCodes, couponCode) {
  const prog = readSheetObjects_(ss, "Programs").find(function (p) { return String(p.id) === String(programId); });
  if (!prog) return { ok: false, error: "برنامه یافت نشد." };

  const uniqueSeats = [];
  (seatCodes || []).forEach(function (c) {
    const s = String(c);
    if (uniqueSeats.indexOf(s) === -1) uniqueSeats.push(s);
  });

  const seatPrice = Number(prog.seat_price) || 250000;
  const seatCount = uniqueSeats.length;
  const subtotal = seatPrice * seatCount;

  const priorCount = user
    ? readSheetObjects_(ss, "Reservations").filter(function (r) {
        return String(r.user_id) === user.id && String(r.status) === "confirmed";
      }).length
    : 0;

  const appliedRedemptions = readSheetObjects_(ss, "DiscountRedemptions").filter(function (r) {
    return String(r.status) === "applied";
  });
  const allDiscounts = readSheetObjects_(ss, "Discounts").map(parseDiscountRow_);

  const candidates = [];
  allDiscounts.forEach(function (d) {
    if (d.status === "active" && d.applicationMethod === "automatic") {
      const res = evaluateSingleDiscount_(d, programId, user, priorCount, seatCount, subtotal, appliedRedemptions);
      if (res.eligible && res.amount > 0) candidates.push(res);
    }
  });

  let couponStatus = null;
  let couponMessage = null;
  let requiresAuth = false;
  const normCode = String(couponCode || "").trim().toUpperCase();

  if (normCode) {
    const found = allDiscounts.find(function (d) {
      return d.applicationMethod === "manual_code" && d.code === normCode;
    });
    if (!found || found.status !== "active") {
      couponStatus = "invalid_code";
      couponMessage = "کد تخفیف واردشده معتبر نیست.";
    } else {
      const res = evaluateSingleDiscount_(found, programId, user, priorCount, seatCount, subtotal, appliedRedemptions);
      if (res.eligible) {
        couponStatus = "valid_code";
        couponMessage = "کد تخفیف معتبر است.";
        candidates.push(res);
      } else {
        couponStatus = res.code;
        couponMessage = res.reason;
        if (res.code === "auth_required") requiresAuth = true;
      }
    }
  }

  let applied = [];
  if (candidates.length > 0) {
    const stackables = candidates.filter(function (c) { return c.discount.stackingPolicy === "stackable"; });
    const bestSingle = candidates.reduce(function (best, cur) {
      if (!best) return cur;
      if (cur.amount > best.amount) return cur;
      if (cur.amount === best.amount && cur.discount.applicationMethod === "manual_code") return cur;
      return best;
    }, null);
    const stackTotal = Math.min(subtotal, stackables.reduce(function (s, c) { return s + c.amount; }, 0));

    if (stackables.length > 0 && stackTotal > bestSingle.amount) {
      let rem = subtotal;
      stackables.forEach(function (c) {
        const used = Math.min(rem, c.amount);
        if (used > 0) {
          applied.push({ discount: c.discount, amount: used });
          rem -= used;
        }
      });
    } else {
      applied = [{ discount: bestSingle.discount, amount: bestSingle.amount }];
    }
  }

  const totalDiscount = Math.min(subtotal, applied.reduce(function (s, x) { return s + x.amount; }, 0));
  const finalAmount = Math.max(0, subtotal - totalDiscount);

  if (couponStatus === "valid_code") {
    const manualApplied = applied.some(function (x) { return x.discount.applicationMethod === "manual_code"; });
    couponStatus = "discount_applied";
    couponMessage = manualApplied
      ? "کد تخفیف با موفقیت اعمال شد."
      : "کد معتبر است، اما تخفیف خودکار با مبلغ بیشتر به نفع شما اعمال شد.";
  }

  return {
    ok: true,
    currency: "IRT",
    seatPrice: seatPrice,
    seatCount: seatCount,
    subtotal: subtotal,
    discountAmount: totalDiscount,
    finalAmount: finalAmount,
    isFree: finalAmount === 0 && seatCount > 0,
    appliedDiscounts: applied.map(function (x) {
      return {
        id: x.discount.id,
        title: x.discount.title,
        method: x.discount.applicationMethod,
        code: x.discount.code || "",
        amount: x.amount,
        reason: x.discount.description || (x.discount.applicationMethod === "automatic" ? "اعمال خودکار بر اساس شرایط شما" : "کد تخفیف " + x.discount.code)
      };
    }),
    couponCode: normCode,
    couponStatus: couponStatus,
    couponMessage: couponMessage,
    requiresAuth: requiresAuth
  };
}

function handlePricingPreview_(req, token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const user = getCurrentUser_(ss, token);
  return evaluatePricingServer_(ss, String(req.programId || ""), user, req.seatCodes || [], req.couponCode || "");
}

/* ============================================================================
   06. ATOMIC RESERVATION & CANCELLATION (LOCKSERVICE PROTECTED)
   ============================================================================ */
function handleReserveSeatsAtomic_(req, token) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const user = getCurrentUser_(ss, token);
    if (!user) return { ok: false, error: "برای ثبت نهایی رزرو، ورود به حساب الزامی است." };

    const programId = String(req.programId || "");
    const seatCodes = Array.isArray(req.seatCodes) ? req.seatCodes.map(String) : [];
    const couponCode = String(req.couponCode || "").trim();
    if (!seatCodes.length) return { ok: false, error: "حداقل یک صندلی باید انتخاب شود." };

    const prog = readSheetObjects_(ss, "Programs").find(function (p) { return String(p.id) === programId; });
    if (!prog) return { ok: false, error: "برنامه یافت نشد." };
    if (String(prog.status) !== "reservation_open") return { ok: false, error: "رزرو برای این برنامه باز نیست." };
    const maxSeats = Number(prog.max_seats_per_user) || 2;
    if (seatCodes.length > maxSeats) return { ok: false, error: "تعداد صندلی بیش از سقف مجاز است." };

    const seatsSh = ss.getSheetByName("Seats");
    const progSeats = readSheetObjects_(ss, "Seats").filter(function (s) { return String(s.program_id) === programId; });
    const seatByCode = {};
    progSeats.forEach(function (s) { seatByCode[String(s.code)] = s; });

    const conflicts = seatCodes.filter(function (c) {
      return !seatByCode[c] || String(seatByCode[c].state) !== "available";
    });
    if (conflicts.length > 0) {
      return { ok: false, error: "صندلی " + conflicts.join(", ") + " دیگر آزاد نیست.", conflicts: conflicts };
    }

    // Re-evaluate pricing & discount caps authoritatively inside LockService (ignores any client-sent totals)
    const pricing = evaluatePricingServer_(ss, programId, user, seatCodes, couponCode);
    if (!pricing.ok) return pricing;
    if (couponCode && pricing.couponStatus !== "discount_applied" && pricing.couponStatus !== "valid_code") {
      return { ok: false, error: pricing.couponMessage || "کد تخفیف معتبر نیست.", couponStatus: pricing.couponStatus };
    }

    // Commit seats
    seatCodes.forEach(function (c) {
      seatsSh.getRange(seatByCode[c]._row, 5).setValue("reserved");
    });

    const resId = "res_" + Utilities.getUuid().slice(0, 8);
    const issueLatin = String(prog.issue_number).replace(/[۰-۹]/g, function (d) { return "۰۱۲۳۴۵۶۷۸۹".indexOf(d); });
    const bookingCode = "NEG-" + issueLatin + "-" + Math.floor(1000 + Math.random() * 9000);
    const now = new Date().toISOString();
    const paymentStatus = pricing.finalAmount === 0 ? "free_reservation" : "pending_payment";

    ss.getSheetByName("Reservations").appendRow([
      resId, bookingCode, programId, user.id, JSON.stringify(seatCodes),
      pricing.subtotal, pricing.discountAmount, pricing.finalAmount,
      JSON.stringify(pricing.appliedDiscounts), paymentStatus, "confirmed", now
    ]);

    const redSh = ss.getSheetByName("DiscountRedemptions");
    pricing.appliedDiscounts.forEach(function (d) {
      redSh.appendRow([
        "red_" + Utilities.getUuid().slice(0, 8), d.id, resId, bookingCode,
        user.id, user.email, user.name, programId,
        d.title, d.code || "", d.reason || "",
        pricing.subtotal, d.amount, pricing.finalAmount, "applied", now
      ]);
    });

    SpreadsheetApp.flush();
    return {
      ok: true,
      bookingCode: bookingCode,
      seatCodes: seatCodes,
      subtotal: pricing.subtotal,
      discountAmount: pricing.discountAmount,
      finalAmount: pricing.finalAmount,
      paymentStatus: paymentStatus,
      appliedDiscounts: pricing.appliedDiscounts
    };
  } finally {
    lock.releaseLock();
  }
}

function handleCancelReservationAtomic_(req, token) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const user = getCurrentUser_(ss, token);
    if (!user) return { ok: false, error: "احراز هویت الزامی است." };

    const bookingCode = String(req.bookingCode || "");
    const resSh = ss.getSheetByName("Reservations");
    const res = readSheetObjects_(ss, "Reservations").find(function (r) {
      return String(r.booking_code) === bookingCode && String(r.status) === "confirmed";
    });
    if (!res) return { ok: false, error: "رزرو یافت نشد." };
    if (String(res.user_id) !== user.id && user.role !== "admin") {
      return { ok: false, error: "شما مجاز به لغو این رزرو نیستید." };
    }

    const seatCodes = safeJsonParse_(res.seat_codes_json, []);
    const seatsSh = ss.getSheetByName("Seats");
    const progSeats = readSheetObjects_(ss, "Seats").filter(function (s) { return String(s.program_id) === String(res.program_id); });
    progSeats.forEach(function (s) {
      if (seatCodes.indexOf(String(s.code)) !== -1) {
        seatsSh.getRange(s._row, 5).setValue("available");
      }
    });

    // Mark reservation cancelled & void its discount redemptions so quota is restored
    resSh.getRange(res._row, 11).setValue("cancelled");
    const redSh = ss.getSheetByName("DiscountRedemptions");
    readSheetObjects_(ss, "DiscountRedemptions").forEach(function (rd) {
      if (String(rd.booking_code) === bookingCode) {
        redSh.getRange(rd._row, 15).setValue("voided");
      }
    });

    SpreadsheetApp.flush();
    return { ok: true, releasedSeats: seatCodes };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
   07. ADMIN RBAC HANDLERS (PROGRAMS, AUDIENCE GROUPS, RULE-BASED DISCOUNTS)
   ============================================================================ */
function handleAdminOverview_(token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!requireAdmin_(ss, token)) return { ok: false, error: "دسترسی مدیریتی تأیید نشد." };

  const groups = readSheetObjects_(ss, "AudienceGroups").map(function (g) {
    return { id: String(g.id), name: String(g.name), slug: String(g.slug), description: String(g.description || "") };
  });
  const memberships = readSheetObjects_(ss, "UserGroupMemberships");
  const users = readSheetObjects_(ss, "Users").map(function (u) {
    return {
      id: String(u.id),
      name: String(u.name),
      email: String(u.email),
      role: String(u.role),
      groupIds: memberships.filter(function (m) { return String(m.user_id) === String(u.id); }).map(function (m) { return String(m.group_id); })
    };
  });
  const discounts = readSheetObjects_(ss, "Discounts").map(parseDiscountRow_).reverse();
  const redemptions = readSheetObjects_(ss, "DiscountRedemptions").map(function (r) {
    return {
      id: String(r.id),
      discountId: String(r.discount_id),
      reservationCode: String(r.booking_code),
      userEmail: String(r.user_email),
      userName: String(r.user_name),
      programId: String(r.program_id),
      discountTitleSnapshot: String(r.discount_title_snapshot),
      discountCodeSnapshot: String(r.discount_code_snapshot || ""),
      subtotalAmount: Number(r.subtotal_amount) || 0,
      discountAmount: Number(r.discount_amount) || 0,
      finalAmount: Number(r.final_amount) || 0,
      status: String(r.status),
      createdAt: String(r.created_at)
    };
  }).reverse();

  return { ok: true, groups: groups, users: users, discounts: discounts, redemptions: redemptions };
}

function handleAdminUpdateProgramStatus_(req, token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!requireAdmin_(ss, token)) return { ok: false, error: "دسترسی مدیریتی تأیید نشد." };
  const programId = String(req.programId || "");
  const status = String(req.status || "");
  if (VALID_PROGRAM_STATUSES.indexOf(status) === -1) return { ok: false, error: "وضعیت نامعتبر است." };

  const sh = ss.getSheetByName("Programs");
  const p = readSheetObjects_(ss, "Programs").find(function (x) { return String(x.id) === programId; });
  if (!p) return { ok: false, error: "برنامه یافت نشد." };
  sh.getRange(p._row, 4).setValue(status);
  if (req.seatPrice !== undefined && req.seatPrice !== null && req.seatPrice !== "") {
    sh.getRange(p._row, 6).setValue(Math.max(0, Number(req.seatPrice) || 0));
  }
  SpreadsheetApp.flush();
  return { ok: true, id: programId, status: status };
}

function handleAdminCreateProgram_(req, token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!requireAdmin_(ss, token)) return { ok: false, error: "دسترسی مدیریتی تأیید نشد." };
  const titleFa = String(req.titleFa || "").trim();
  if (!titleFa) return { ok: false, error: "عنوان فارسی فیلم الزامی است." };

  const id = "prog-" + Date.now().toString().slice(-5);
  const issue = String(req.issueNumber || "۰۱۶");
  const phase = req.phase === "past" ? "past" : "upcoming";
  const status = VALID_PROGRAM_STATUSES.indexOf(req.status) !== -1 ? req.status : "reservation_open";
  const seatPrice = Math.max(0, Number(req.seatPrice) || 250000);
  const maxSeats = Math.max(1, Number(req.maxSeatsPerUser) || 2);

  const film = {
    titleFa: titleFa,
    titleEn: String(req.titleEn || "").trim(),
    director: String(req.director || "").trim(),
    cast: String(req.cast || "").split("،").map(function (s) { return s.trim(); }).filter(Boolean),
    year: Number(req.year) || 2024,
    ratingValue: String(req.ratingValue || "—"),
    ratingSource: String(req.ratingSource || "IMDb"),
    poster: String(req.poster || "assets/poster_perfect_days.webp"),
    synopsis: String(req.synopsis || "").trim()
  };
  const discussion = {
    theme: String(req.theme || "").trim(),
    guests: req.guestName ? [{ monogram: "م.ن", name: String(req.guestName), specialty: String(req.guestSpecialty || ""), bio: String(req.guestBio || "") }] : []
  };
  const ev = {
    dateFa: String(req.dateFa || "").trim(),
    timeFa: String(req.timeFa || "").trim(),
    venueName: String(req.venueName || "سالن نمایش مستقل نگاتیو").trim(),
    address: String(req.address || "").trim()
  };
  const policy = { maxSeatsPerUser: maxSeats, holdMinutes: 5, policyNote: "حداکثر " + maxSeats + " صندلی برای هر حساب کاربری." };

  ss.getSheetByName("Programs").appendRow([
    id, issue, phase, status, "false", seatPrice, maxSeats,
    JSON.stringify(film), JSON.stringify(discussion), JSON.stringify(ev), JSON.stringify(policy)
  ]);
  createDefaultSeatsForProgram_(ss, id, ["A1", "A8", "E1", "E8"]);
  SpreadsheetApp.flush();
  return { ok: true, id: id };
}

function handleAdminSaveGroup_(req, token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!requireAdmin_(ss, token)) return { ok: false, error: "دسترسی مدیریتی تأیید نشد." };
  const name = String(req.name || "").trim();
  const description = String(req.description || "").trim();
  if (!name) return { ok: false, error: "نام گروه الزامی است." };

  const sh = ss.getSheetByName("AudienceGroups");
  const groups = readSheetObjects_(ss, "AudienceGroups");
  if (req.id) {
    const existing = groups.find(function (g) { return String(g.id) === String(req.id); });
    if (!existing) return { ok: false, error: "گروه یافت نشد." };
    sh.getRange(existing._row, 2).setValue(name);
    sh.getRange(existing._row, 4).setValue(description);
    SpreadsheetApp.flush();
    return { ok: true, id: String(req.id) };
  }
  const gid = "grp_" + Utilities.getUuid().slice(0, 8);
  const slug = "g-" + Date.now();
  sh.appendRow([gid, name, slug, description, new Date().toISOString()]);
  SpreadsheetApp.flush();
  return { ok: true, id: gid };
}

function handleAdminDeleteGroup_(req, token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!requireAdmin_(ss, token)) return { ok: false, error: "دسترسی مدیریتی تأیید نشد." };
  const gid = String(req.id || "");
  const sh = ss.getSheetByName("AudienceGroups");
  const rows = readSheetObjects_(ss, "AudienceGroups");
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i].id) === gid) sh.deleteRow(rows[i]._row);
  }
  const memSh = ss.getSheetByName("UserGroupMemberships");
  const mems = readSheetObjects_(ss, "UserGroupMemberships");
  for (let i = mems.length - 1; i >= 0; i--) {
    if (String(mems[i].group_id) === gid) memSh.deleteRow(mems[i]._row);
  }
  SpreadsheetApp.flush();
  return { ok: true };
}

function handleAdminAssignUserGroups_(req, token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const admin = requireAdmin_(ss, token);
  if (!admin) return { ok: false, error: "دسترسی مدیریتی تأیید نشد." };
  const userIds = Array.isArray(req.userIds) ? req.userIds.map(String) : [];
  const groupIds = Array.isArray(req.groupIds) ? req.groupIds.map(String) : [];
  const mode = req.mode || "add"; // add | remove | toggle

  const memSh = ss.getSheetByName("UserGroupMemberships");
  const existing = readSheetObjects_(ss, "UserGroupMemberships");
  const now = new Date().toISOString();

  // Remove first (descending row order)
  const rowsToDelete = [];
  const existingPairs = {};
  existing.forEach(function (m) {
    const key = String(m.user_id) + "|" + String(m.group_id);
    existingPairs[key] = m._row;
  });

  userIds.forEach(function (uid) {
    groupIds.forEach(function (gid) {
      const key = uid + "|" + gid;
      const has = Boolean(existingPairs[key]);
      if ((mode === "remove" || mode === "toggle") && has) {
        rowsToDelete.push(existingPairs[key]);
      } else if ((mode === "add" || mode === "toggle") && !has) {
        memSh.appendRow([uid, gid, admin.id, now]);
      }
    });
  });

  rowsToDelete.sort(function (a, b) { return b - a; }).forEach(function (r) { memSh.deleteRow(r); });
  SpreadsheetApp.flush();
  return { ok: true };
}

function handleAdminSaveDiscount_(req, token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!requireAdmin_(ss, token)) return { ok: false, error: "دسترسی مدیریتی تأیید نشد." };

  const title = String(req.title || "").trim();
  const method = String(req.applicationMethod || "manual_code");
  const dtype = String(req.discountType || "percentage");
  const dval = Math.max(0, Number(req.discountValue) || 0);
  const status = VALID_DISCOUNT_STATUSES.indexOf(req.status) !== -1 ? req.status : "active";
  const code = method === "manual_code" ? String(req.code || "").trim().toUpperCase() : "";

  if (!title || VALID_APP_METHODS.indexOf(method) === -1 || VALID_DISCOUNT_TYPES.indexOf(dtype) === -1) {
    return { ok: false, error: "اطلاعات پایه تخفیف نامعتبر است." };
  }
  if (method === "manual_code" && !code) return { ok: false, error: "برای تخفیف با کد دستی، وارد کردن کد الزامی است." };
  if (dtype === "percentage" && dval > 100) return { ok: false, error: "درصد تخفیف نمی‌تواند بیش از ۱۰۰ باشد." };

  const sh = ss.getSheetByName("Discounts");
  const all = readSheetObjects_(ss, "Discounts");
  const now = new Date().toISOString();

  // Prevent duplicate active coupon codes
  if (code && all.some(function (x) { return String(x.code).toUpperCase() === code && String(x.id) !== String(req.id || ""); })) {
    return { ok: false, error: "کد تخفیف تکراری است." };
  }

  const rowValues = [
    req.id ? String(req.id) : "disc_" + Utilities.getUuid().slice(0, 8),
    title,
    String(req.description || "").trim(),
    status,
    method,
    code,
    dtype,
    dval,
    req.maxDiscountAmount !== null && req.maxDiscountAmount !== "" && req.maxDiscountAmount !== undefined ? Number(req.maxDiscountAmount) : "",
    req.programScopeType === "specific" ? "specific" : "all",
    JSON.stringify(Array.isArray(req.programIds) ? req.programIds : []),
    req.conditionLogic === "OR" ? "OR" : "AND",
    req.stackingPolicy === "stackable" ? "stackable" : "best_only",
    String(req.startsAt || ""),
    String(req.expiresAt || ""),
    req.maxTotalUses !== null && req.maxTotalUses !== "" && req.maxTotalUses !== undefined ? Number(req.maxTotalUses) : "",
    req.maxUsesPerUser !== null && req.maxUsesPerUser !== "" && req.maxUsesPerUser !== undefined ? Number(req.maxUsesPerUser) : "",
    JSON.stringify(Array.isArray(req.rules) ? req.rules : []),
    now,
    now
  ];

  if (req.id) {
    const existing = all.find(function (x) { return String(x.id) === String(req.id); });
    if (!existing) return { ok: false, error: "تخفیف یافت نشد." };
    rowValues[18] = existing.created_at || now;
    sh.getRange(existing._row, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sh.appendRow(rowValues);
  }
  SpreadsheetApp.flush();
  return { ok: true, id: rowValues[0] };
}

function handleAdminUpdateDiscountStatus_(req, token) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!requireAdmin_(ss, token)) return { ok: false, error: "دسترسی مدیریتی تأیید نشد." };
  const id = String(req.id || "");
  const status = String(req.status || "");
  if (VALID_DISCOUNT_STATUSES.indexOf(status) === -1) return { ok: false, error: "وضعیت نامعتبر است." };

  const sh = ss.getSheetByName("Discounts");
  const existing = readSheetObjects_(ss, "Discounts").find(function (x) { return String(x.id) === id; });
  if (!existing) return { ok: false, error: "تخفیف یافت نشد." };
  sh.getRange(existing._row, 4).setValue(status);
  sh.getRange(existing._row, 20).setValue(new Date().toISOString());
  SpreadsheetApp.flush();
  return { ok: true, id: id, status: status };
}
