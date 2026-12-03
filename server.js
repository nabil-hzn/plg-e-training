const express = require("express");
const fs = require("fs");
const path = require("path");
const { OAuth2Client, GoogleAuth } = require("google-auth-library");
const { Pool } = require("pg");
const nodemailer = require("nodemailer");
const { PDFDocument: PDFLibDocument, StandardFonts, rgb } = require("pdf-lib");
// xlsx-js-style: drop-in SheetJS fork that can write cell styles (bold headers in report workbooks).
const XLSX = require("xlsx-js-style");

const PORT = process.env.PORT || 8080;
const GOOGLE_CLIENT_ID = "227812054893-j5v8p1bcitmogi79obl7alhlt98f173j.apps.googleusercontent.com";
const ALLOWED_DOMAIN = "pontiacland.com";
/* Shared passphrase for the temporary "Login as (testing)" line on the login page
   (POST /api/login-as). Anyone who knows this can log in as any employee with no Google
   auth at all, so keep it out of the page source and rotate/remove it once testing is done. */
const LOGIN_AS_KEY = "plg-test-8f2k1";
/* HR approver (PIC) is per-employee-department: departments matching mpplDeptKeywords go to
   hrPicMppl, every other department to hrPicDefault. Bonded registrations (fee >= bondFeeThreshold,
   signed bond letter on file) go to bondHr instead — see mapCourse()'s hrApprover field. */
/* HR-editable configuration (Settings page, HR only). Every value that used to be a hardcoded
   constant here — HR PIC routing, bond signatory, bond fee threshold, annual targets, training
   categories, bond letter wording — now lives in the etraining_settings table (one row per
   top-level key, JSONB value), merged over these defaults. A missing row just means "use the
   default", so a fresh database behaves exactly like the old hardcoded build.
   SETTINGS is read synchronously everywhere; refreshSettingsIfStale() (middleware below) reloads
   it from the DB at most every SETTINGS_TTL_MS so a save on one Cloud Run instance reaches the
   others within that window. The client gets the same object via GET /api/settings. */
const BOND_COURSE_TABLE_DEFAULT = [
  "Name of Course : <<[courseTitle]>>",
  "Training Provider : <<[courseProvider]>>",
  "Course Fee : <<[courseFeePerPax]>>",
].join("\n");
/* Course feedback form. Each course has its own form (etraining_training.feedback_form, edited by
   HR from that course's page — see feedbackFormForTraining); a course nobody has customised uses
   this standard form. Sections are either a rating "grid" (rows of statements × answer columns,
   one choice per row) or a free "text" answer. Ids are stable so a response keeps pointing at the
   right question after HR rewords or reorders the form. */
const AGREE_5 = ["Strongly agree", "Agree", "Neutral / Not sure", "Disagree", "Strongly disagree"];
const FEEDBACK_FORM_DEFAULT = {
  sections: [
    { id: "course_eval", type: "grid", title: "Course Evaluation", required: true, columns: AGREE_5, rows: [
      { id: "ce1", text: "The course achieved its stated objectives." },
      { id: "ce2", text: "The coverage and depth of the course were adequate." },
      { id: "ce3", text: "The course materials and handouts were well-designed and well-organized." },
      { id: "ce4", text: "There was appropriate use of case discussion, role play and group work to aid understanding of the subject matter." },
      { id: "ce5", text: "The concepts and skills presented will be useful and relevant to my work." },
    ] },
    { id: "course_duration", type: "grid", title: "Course Duration", required: true, columns: ["Too long", "Too short", "Just right"], rows: [
      { id: "cd1", text: "The duration of the course felt" },
    ] },
    { id: "facilitator_eval", type: "grid", title: "Facilitator Evaluation", required: true,
      columns: ["Strongly agree", "Agree", "Neutral", "Disagree", "Strongly disagree"], rows: [
      { id: "fe1", text: "The facilitator has good knowledge and practical understanding of the subject matter." },
      { id: "fe2", text: "The facilitator was effective in communicating ideas and concepts." },
      { id: "fe3", text: "The facilitator was able to engage participants and make the session interesting." },
      { id: "fe4", text: "The facilitator used good examples and other teaching aids." },
      { id: "fe5", text: "Instructor was available and helpful." },
      { id: "fe6", text: "Grading was prompt and had useful feedback." },
    ] },
    { id: "logistics", type: "grid", title: "Training Logistics", required: true,
      columns: ["Strongly agree", "Agree", "Neutral", "Disagree", "Strongly disagree"], rows: [
      { id: "tl1", text: "The training environment was conducive for learning." },
      { id: "tl2", text: "Teaching aids such as projectors, audio visual and training equipment were used appropriately." },
      { id: "tl3", text: "The class size was appropriate for learning to take place." },
    ] },
    { id: "overall", type: "grid", title: "Overall Training Evaluation", required: true,
      columns: ["Strongly Agree", "Agree", "Neutral / Not Sure", "Disagree", "Strongly Disagree"], rows: [
      { id: "ov1", text: "Overall, I am satisfied with the training." },
    ] },
    { id: "most_useful", type: "text", title: "What aspects of this course were most useful or valuable?", required: true },
    { id: "improve", type: "text", title: "How would you improve this course?", required: false },
  ],
};
/* Course categories (HR list, 2026-10-14). The previous default list is kept only so the boot
   migration below can swap a still-unchanged saved list over to this one. */
const TRAINING_CATEGORIES_2026 = [
  "Artificial Intelligence (AI)",
  "Business Management (BM)",
  "Business Writing",
  "Communication Skills",
  "Critical Core Skills (CCS)",
  "Customer Service",
  "Data Protection",
  "Financial Management",
  "Generic Productivity & Supply Chain",
  "Human Resource (HR) / Industrial Relation (IR)",
  "Information Technology (IT)",
  "Leadership",
  "Marketing & Sales",
  "On-the-job Training (OJT)",
  "Professional Excellence",
  "Safety & Health",
  "Sustainability",
];
const TRAINING_CATEGORIES_OLD = [
  "Leadership & Management", "Technical & Digital Skills", "Compliance & Regulatory", "Soft Skills & Communication",
  "Health, Safety & Environment", "Finance & Business", "Sales & Customer Service", "Other",
];
const SETTINGS_DEFAULTS = {
  hrPicMppl: { name: "Angel Cheah", email: "angel.cheah@pontiacland.com" },
  hrPicDefault: { name: "Eileen Wong", email: "eileen.wong@pontiacland.com" },
  mpplDeptKeywords: ["ENGINEERING", "HOUSEKEEPING", "PROPERTY MANAGEMENT", "PROTECTION MANAGEMENT"],
  /* Only the email is stored; name/title are looked up from the Employee List
     (etraining_employee_directory) by resolveSettingsPerson() on every settings load (same for
     the two HR PICs). The name/title here
     are just the fallback if that email has no directory row. */
  bondHr: { name: "Annie Ong", email: "annie.ong@pontiacland.com", title: "Chief Human Resources Officer" },
  bondFeeThreshold: 1200,
  /* Annual per-employee training budget (Overview budget ring + the manager-approval skip-HR rule)
     and annual hours target (Overview ring, Report % of Accomplishment, quarterly HOD workbook). */
  targetBudget: 5000,
  /* Hours target is per company code (Employee List companyCode): PLPL / MPL / MPPL. targetHours
     is the fallback for anyone with a blank or other company code. The budget is one figure for
     everyone. */
  targetHours: 40,
  targetHoursPlpl: 22,
  targetHoursMpl: 22,
  targetHoursMppl: 22,
  /* Per occupation code (Employee List job_category = Sheet's jobCategory): annual training
     budget and the course fee at/above which a bond letter is required. An employee whose code
     isn't listed falls back to targetBudget / bondFeeThreshold above. */
  occupationLimits: [
    { code: "DIR", budget: 9999999, bondAmount: 9999999 },
    { code: "SVP", budget: 800, bondAmount: 1200 },
    { code: "EVP", budget: 800, bondAmount: 1200 },
    { code: "CEO", budget: 800, bondAmount: 1200 },
    { code: "VP", budget: 800, bondAmount: 1200 },
    { code: "AVP", budget: 800, bondAmount: 1200 },
    { code: "AM", budget: 500, bondAmount: 1200 },
    { code: "SNRMGR", budget: 500, bondAmount: 1200 },
    { code: "MGR", budget: 500, bondAmount: 1200 },
    { code: "EXEC", budget: 400, bondAmount: 1200 },
    { code: "NON-EXEC", budget: 250, bondAmount: 800 },
    { code: "NON-EXEC(ADMIN)", budget: 250, bondAmount: 800 },
    { code: "INTERN", budget: 0, bondAmount: 0 },
  ],
  trainingCategories: TRAINING_CATEGORIES_2026,
  /* Bond letter body, as one free-text template written the same way as HR's Word template (see
     bondLetterBlocks()): blank line = new paragraph, <<[field]>> = merge field, and a group of
     "Label : value" lines = the colon-aligned course table. */
  bondLetter: {
    body: [
      "1. You will be attending the following training programme (“Course”) from <<[courseStartDate]>> to <<[courseEndDate]>>.",
      BOND_COURSE_TABLE_DEFAULT,
      "2. In consideration of the Company sponsorship of the abovementioned Course, you hereby agree that you shall continue to serve the Company for a period of six (6) months (hereinafter called “Bond Period”) upon successful completion of the Course.",
      "3. In the event that you resign or there is a termination of your services during the Bond Period, or if you fail to fulfill/comply with the Course requirements, you shall immediately pay the Company the full Course fees.",
      "4. We thank you for your interest in developing your professional skills and expertise by attending this programme and look forward to your fruitful learning experience.",
    ].join("\n\n"),
  },
};
const SETTINGS_KEYS = Object.keys(SETTINGS_DEFAULTS);
const SETTINGS_TTL_MS = 30 * 1000;
var SETTINGS = JSON.parse(JSON.stringify(SETTINGS_DEFAULTS));
var settingsLoadedAt = 0;

async function loadSettings() {
  var result = await pool.query("SELECT key, value FROM etraining_settings");
  var next = JSON.parse(JSON.stringify(SETTINGS_DEFAULTS));
  result.rows.forEach(function (r) {
    if (SETTINGS_KEYS.indexOf(r.key) !== -1 && r.value !== null && r.value !== undefined) next[r.key] = r.value;
  });
  next.bondLetter = { body: bondLetterBody(next.bondLetter) };
  for (var i = 0; i < SETTINGS_PERSON_KEYS.length; i++) {
    var pk = SETTINGS_PERSON_KEYS[i];
    next[pk] = await resolveSettingsPerson(pk, next[pk] && next[pk].email);
  }
  SETTINGS = next;
  settingsLoadedAt = Date.now();
  try {
    var hist = await pool.query("SELECT year, value FROM etraining_target_history");
    var nextHistory = {};
    hist.rows.forEach(function (r) { nextHistory[r.year] = r.value; });
    TARGET_HISTORY = nextHistory;
  } catch (err) { console.error("Failed to load target history (keeping last known):", err); }
}

/* Hours targets + budgets are per year: when HR changes them, the values in force until then are
   frozen for past years (etraining_target_history), so old reports keep their old KPI/budget.
   A history row for year Y holds the values that applied up to and including Y. */
const TARGET_SETTING_KEYS = ["targetHours", "targetHoursPlpl", "targetHoursMpl", "targetHoursMppl", "targetBudget", "occupationLimits"];
var TARGET_HISTORY = {};
function targetSnapshot(s) {
  var out = {};
  TARGET_SETTING_KEYS.forEach(function (k) { out[k] = s[k]; });
  return out;
}
/* Settings to use for a year's targets/budgets. The current year (or no year) uses the live
   values; a past year uses the earliest history row at or after it, else the live values. */
function settingsForYear(year) {
  var y = parseInt(year, 10);
  if (!Number.isFinite(y) || y >= sgtYear()) return SETTINGS;
  var years = Object.keys(TARGET_HISTORY).map(Number).filter(function (h) { return h >= y; }).sort(function (a, b) { return a - b; });
  if (!years.length) return SETTINGS;
  return Object.assign({}, SETTINGS, TARGET_HISTORY[years[0]]);
}
/* Settings that name a person (HR PICs, bond signatory) store only the email; name/title are
   resolved from the Employee List (etraining_employee_directory) on every load. Falls back to the
   defaults' name/title only for that key's default email, otherwise to the email itself. */
const SETTINGS_PERSON_KEYS = ["hrPicDefault", "hrPicMppl", "bondHr"];
async function resolveSettingsPerson(key, email) {
  var fallback = SETTINGS_DEFAULTS[key];
  var e = String(email || fallback.email).trim().toLowerCase();
  var row = null;
  try {
    var res = await pool.query("SELECT name, title FROM etraining_employee_directory WHERE lower(email) = $1", [e]);
    row = res.rows[0] || null;
  } catch (err) { console.error("Settings person lookup failed (" + key + "):", err); }
  var isDefault = e === fallback.email;
  return {
    email: e,
    name: (row && row.name) || (isDefault ? fallback.name : e),
    title: (row && row.title) || (isDefault ? fallback.title || "" : ""),
    inUserList: !!row,
  };
}
async function refreshSettingsIfStale() {
  if (Date.now() - settingsLoadedAt < SETTINGS_TTL_MS) return;
  try { await loadSettings(); } catch (err) { console.error("Failed to reload settings (keeping last known):", err); settingsLoadedAt = Date.now(); }
}

function userFacingError(message) {
  var err = new Error(message);
  err.userFacing = true;
  return err;
}
/* Validates/normalizes one PUT /api/settings body into a full settings object. Throws a
   userFacingError on bad input; anything not supplied keeps its current value. */
function normalizeSettings(input) {
  var b = input || {};
  var out = JSON.parse(JSON.stringify(SETTINGS));
  function str(v) { return String(v === undefined || v === null ? "" : v).trim(); }
  function email(v, label) {
    var e = str(v).toLowerCase();
    if (!/^[^\s@]+@[^\s@]+$/.test(e)) throw userFacingError(label + " email is not valid.");
    return e;
  }
  function list(v, label) {
    var arr = (Array.isArray(v) ? v : []).map(str).filter(Boolean);
    var seen = {};
    arr = arr.filter(function (x) { var k = x.toLowerCase(); if (seen[k]) return false; seen[k] = true; return true; });
    if (!arr.length) throw userFacingError(label + " needs at least one entry.");
    return arr;
  }
  function positive(v, label) {
    var n = Number(v);
    if (!isFinite(n) || n <= 0) throw userFacingError(label + " must be a number greater than 0.");
    return n;
  }
  // People are email only — name/title come from the Employee List (resolveSettingsPerson), never the request.
  if (b.hrPicDefault !== undefined) out.hrPicDefault = { email: email(b.hrPicDefault && b.hrPicDefault.email, "Corporate HR PIC") };
  if (b.hrPicMppl !== undefined) out.hrPicMppl = { email: email(b.hrPicMppl && b.hrPicMppl.email, "MPPL HR PIC") };
  if (b.mpplDeptKeywords !== undefined) out.mpplDeptKeywords = list(b.mpplDeptKeywords, "MPPL departments").map(function (x) { return x.toUpperCase(); });
  if (b.bondHr !== undefined) out.bondHr = { email: email(b.bondHr && b.bondHr.email, "HR signatory") };
  if (b.bondFeeThreshold !== undefined) out.bondFeeThreshold = positive(b.bondFeeThreshold, "Bond fee threshold");
  if (b.targetBudget !== undefined) out.targetBudget = positive(b.targetBudget, "Annual training budget");
  if (b.targetHours !== undefined) out.targetHours = positive(b.targetHours, "Annual training hours");
  if (b.targetHoursPlpl !== undefined) out.targetHoursPlpl = positive(b.targetHoursPlpl, "PLPL annual training hours");
  if (b.targetHoursMpl !== undefined) out.targetHoursMpl = positive(b.targetHoursMpl, "MPL annual training hours");
  if (b.targetHoursMppl !== undefined) out.targetHoursMppl = positive(b.targetHoursMppl, "MPPL annual training hours");
  if (b.trainingCategories !== undefined) out.trainingCategories = list(b.trainingCategories, "Training categories");
  if (b.occupationLimits !== undefined) {
    var seenCodes = {};
    out.occupationLimits = (Array.isArray(b.occupationLimits) ? b.occupationLimits : []).map(function (r) {
      var code = str(r && r.code).toUpperCase();
      if (!code) return null;
      if (seenCodes[code]) throw userFacingError("Occupation code " + code + " is listed twice.");
      seenCodes[code] = true;
      var budget = (r.budget === null || r.budget === "") ? NaN : Number(r.budget);
      var bond = (r.bondAmount === null || r.bondAmount === "") ? NaN : Number(r.bondAmount);
      if (!isFinite(budget) || budget < 0) throw userFacingError("Budget for " + code + " must be 0 or more.");
      if (!isFinite(bond) || bond < 0) throw userFacingError("Bond letter amount for " + code + " must be 0 or more.");
      return { code: code, budget: budget, bondAmount: bond };
    }).filter(Boolean);
  }
  if (b.bondLetter !== undefined) {
    var bl = b.bondLetter || {};
    out.bondLetter = { body: bondLetterBody(bl).replace(/\r\n/g, "\n").trim() };
    if (!out.bondLetter.body) throw userFacingError("Bond letter template is required.");
  }
  return out;
}

/* Validates an HR-edited feedback form. Keeps the ids it's given (so existing responses still line
   up) and mints new ones for new sections/rows. Throws userFacingError on bad input. */
function normalizeFeedbackForm(v) {
  function str(x) { return String(x === undefined || x === null ? "" : x).trim(); }
  var used = {};
  function makeId(prefix, given) {
    var id = str(given);
    if (!/^[A-Za-z0-9_-]{1,40}$/.test(id) || used[id]) {
      do { id = prefix + Math.random().toString(36).slice(2, 8); } while (used[id]);
    }
    used[id] = true;
    return id;
  }
  var sections = (v && Array.isArray(v.sections)) ? v.sections : [];
  var out = sections.map(function (s, i) {
    var title = str(s && s.title);
    if (!title) throw userFacingError("Question " + (i + 1) + " needs a title.");
    var sec = { id: makeId("q", s.id), type: s.type === "text" ? "text" : "grid", title: title, required: !!s.required };
    if (sec.type === "grid") {
      var seen = {};
      sec.columns = (Array.isArray(s.columns) ? s.columns : []).map(str).filter(function (c) {
        if (!c || seen[c.toLowerCase()]) return false;
        seen[c.toLowerCase()] = true;
        return true;
      });
      if (sec.columns.length < 2) throw userFacingError("\"" + title + "\" needs at least 2 answer options.");
      sec.rows = (Array.isArray(s.rows) ? s.rows : [])
        .filter(function (r) { return str(r && r.text); })
        .map(function (r) { return { id: makeId("r", r.id), text: str(r.text) }; });
      if (!sec.rows.length) throw userFacingError("\"" + title + "\" needs at least 1 statement.");
    }
    return sec;
  });
  if (!out.length) throw userFacingError("The feedback form needs at least one question.");
  return { sections: out };
}
/* The feedback form a course currently uses: its own HR-edited form, else the standard one. */
function feedbackFormForTraining(training) {
  return (training && training.feedback_form && Array.isArray(training.feedback_form.sections)) ? training.feedback_form : FEEDBACK_FORM_DEFAULT;
}
/* Checks one employee's answers against the current form: every row of a required grid and every
   required text answer must be filled, and grid answers must be one of that grid's options.
   Returns the cleaned answers ({sectionId: text} or {sectionId: {rowId: optionLabel}}). */
function normalizeSurveyAnswers(form, input) {
  var a = input || {};
  var out = {};
  form.sections.forEach(function (s) {
    if (s.type === "text") {
      var text = String(a[s.id] === undefined || a[s.id] === null ? "" : a[s.id]).trim().slice(0, 4000);
      if (s.required && !text) throw userFacingError("Please answer: " + s.title);
      if (text) out[s.id] = text;
      return;
    }
    var given = (a[s.id] && typeof a[s.id] === "object") ? a[s.id] : {};
    var picked = {};
    s.rows.forEach(function (r) {
      var choice = given[r.id];
      if (choice !== undefined && choice !== null && s.columns.indexOf(String(choice)) !== -1) picked[r.id] = String(choice);
      else if (s.required) throw userFacingError("Please answer every statement in: " + s.title);
    });
    if (Object.keys(picked).length) out[s.id] = picked;
  });
  return out;
}

/* Annual hours target for one employee, by company code (PLPL / MPL / MPPL); anyone else gets
   the fallback targetHours. year (optional) = that year's target (see settingsForYear). */
function targetHoursForEmployee(emp, year) {
  var s = settingsForYear(year);
  var code = String((emp && emp.companyCode) || "").trim().toUpperCase();
  if (code === "PLPL") return s.targetHoursPlpl;
  if (code === "MPL") return s.targetHoursMpl;
  if (code === "MPPL") return s.targetHoursMppl;
  return s.targetHours;
}

/* Budget + bond letter amount for one employee by occupation code (jobCategory); codes not in
   occupationLimits fall back to targetBudget / bondFeeThreshold. year (optional) picks that
   year's budget; the bond amount is always the live one. */
function occupationLimitsForEmployee(emp, year) {
  var code = String((emp && emp.jobCategory) || "").trim().toUpperCase();
  function rowIn(s) { return code ? (s.occupationLimits || []).filter(function (r) { return r.code === code; })[0] : null; }
  var bondRow = rowIn(SETTINGS);
  var yearSettings = settingsForYear(year);
  var budgetRow = rowIn(yearSettings);
  return {
    budget: budgetRow ? (Number(budgetRow.budget) || 0) : yearSettings.targetBudget,
    bondAmount: bondRow ? (Number(bondRow.bondAmount) || 0) : SETTINGS.bondFeeThreshold,
  };
}
/* A paid course at/above the employee's bond letter amount needs a signed bond (a free course
   never does, even for a code whose amount is 0). */
function requiresBondFor(emp, fee) {
  var f = Number(fee) || 0;
  return f > 0 && f >= occupationLimitsForEmployee(emp).bondAmount;
}
function bondRequiredMessage(emp) {
  return "A signed bond letter is required for courses with a fee of $" + occupationLimitsForEmployee(emp).bondAmount + " or more.";
}

/* Course category from a request body: one of the configured categories, else null — callers
   creating a course store '' for null; updates keep the course's existing value (COALESCE), so a
   course still on a retired category isn't silently changed by an unrelated edit. */
function categoryOf(b) {
  var c = String((b && b.category) || "").trim();
  return SETTINGS.trainingCategories.indexOf(c) !== -1 ? c : null;
}

function hrPicForDept(dept) {
  var d = String(dept || "").toUpperCase();
  return SETTINGS.mpplDeptKeywords.some(function (k) { return d.indexOf(k) !== -1; }) ? SETTINGS.hrPicMppl : SETTINGS.hrPicDefault;
}
/* Every email that counts as a designated HR approver (scopes the HR pending queue). */
function hrApproverEmails() {
  return [SETTINGS.hrPicMppl.email, SETTINGS.hrPicDefault.email, SETTINGS.bondHr.email].map(function (e) { return String(e || "").toLowerCase(); });
}
/* Real HR bond letter templates — the actual PDFs HR exported from their Word files (Drive
   folder 1L_IYo8axO4VsbGPjbOJvjW5AG7X5ISmg), one per company code, each with its own real
   letterhead logo AND footer (entity name/address/phone/UEN — baked into the PDF, not
   reconstructed). All three share byte-identical body wording/layout (only the letterhead/footer
   differ), confirmed by diffing their extracted text. Rather than rebuilding the letter from
   scratch (which was losing the real header/footer — PDFKit can only draw what it's told to),
   this loads the real template PDF for the employee's company code and overlays the merge-field
   values directly onto it with pdf-lib, leaving the letterhead/footer artwork untouched. */
const BOND_TEMPLATE_PATHS = {
  MPL: path.join(__dirname, "bond-letter-mpl.pdf"),
  MPPL: path.join(__dirname, "bond-letter-mppl.pdf"),
  PLPL: path.join(__dirname, "bond-letter-plpl.pdf"),
};
const BOND_TEMPLATE_DEFAULT = "MPL";
function bondTemplatePathForCompanyCode(companyCode) {
  var code = String(companyCode || "").trim().toUpperCase();
  return BOND_TEMPLATE_PATHS[code] || BOND_TEMPLATE_PATHS[BOND_TEMPLATE_DEFAULT];
}

/* Merge fields HR can use inside the bond letter wording (Settings page lists these). */
/* Merge fields HR can use in the bond letter wording, written <<[name]>> exactly like HR's Word
   template (Settings page lists these). Matched case-insensitively against drawBondLetter()'s `f`. */
const BOND_PLACEHOLDERS = ["courseStartDate", "courseEndDate", "courseTitle", "courseProvider", "courseFeePerPax", "employeeName", "employeeFullName", "Department", "occupationCode"];
function fillBondPlaceholders(text, f) {
  var byLower = {};
  Object.keys(f).forEach(function (k) { byLower[k.toLowerCase()] = f[k]; });
  return String(text || "").replace(/<<\[(\w+)\]>>/g, function (m, k) {
    var known = BOND_PLACEHOLDERS.some(function (p) { return p.toLowerCase() === k.toLowerCase(); });
    var v = byLower[k.toLowerCase()];
    return known && v !== undefined && typeof v !== "object" ? String(v) : m;
  });
}
/* The letter body is one free-text template (Settings page): blocks separated by a blank line, a
   single newline inside a block is a forced line break, and a block of 2+ "Label : value" lines is
   drawn as the colon-aligned course table (like "Name of Course : <<[courseTitle]>>").
   bondLetterBody() also upgrades earlier saved shapes: {intro, paragraphs[]} (revision 00110) and
   the {courseDetails} token / {field} placeholders (revision 00111). */
const BOND_TABLE_LINE = /^\s*([^:]{1,40}?)\s*:\s*(.*)$/;
function bondLetterBody(letter) {
  if (!letter) return "";
  var body = typeof letter.body === "string"
    ? letter.body
    : [letter.intro || "", "{courseDetails}"].concat(letter.paragraphs || []).filter(Boolean).join("\n\n");
  return body
    .replace(/(^|\n)[ \t]*\{courseDetails\}[ \t]*(?=\n|$)/g, function (m, pre) { return pre + BOND_COURSE_TABLE_DEFAULT; })
    .replace(/\{(\w+)\}/g, function (m, k) {
      return BOND_PLACEHOLDERS.some(function (p) { return p.toLowerCase() === k.toLowerCase(); }) ? "<<[" + k + "]>>" : m;
    });
}
/* Returns [{table:[[label, value], ...]} | {lines:[...]}] — wording from SETTINGS.bondLetter
   unless `f.letter` overrides it (the Settings page's unsaved-draft preview). */
function bondLetterBlocks(f) {
  var body = bondLetterBody(f.letter || SETTINGS.bondLetter).replace(/\r\n/g, "\n");
  return body.split(/\n[ \t]*\n/).map(function (b) { return b.replace(/^\n+|\n+$/g, ""); }).filter(function (b) { return b.trim(); })
    .map(function (b) {
      var lines = fillBondPlaceholders(b, f).split("\n").map(function (l) { return l.replace(/\s+$/, ""); });
      var isTable = lines.length >= 2 && lines.every(function (l) { return BOND_TABLE_LINE.test(l); });
      if (isTable) return { table: lines.map(function (l) { var m = l.match(BOND_TABLE_LINE); return [m[1].trim(), m[2].trim()]; }) };
      return { lines: lines };
    });
}
function wrapTextToWidth(text, font, size, maxWidth) {
  var words = text.split(" ");
  var lines = [];
  var line = "";
  words.forEach(function (w) {
    var test = line ? line + " " + w : w;
    if (font.widthOfTextAtSize(test, size) > maxWidth && line) {
      lines.push(line);
      line = w;
    } else {
      line = test;
    }
  });
  if (line) lines.push(line);
  return lines;
}

/* Shared layout for both the blank template and the signed letter — `f` carries every merge
   field the source templates use (createdDate, employeeFullName, occupationCode, department,
   employeeName, courseStartDate, courseEndDate, courseTitle, courseProvider, courseFeePerPax)
   plus an optional `signature` { pngDataUrl, signedAt } for the signed copy. Coordinates were
   measured directly off the real template's text layout (page is US Letter, 612x792pt) so the
   redrawn body lines sit where the original merge-field placeholders did; everything above y=700
   (the logo) and below y=90 (the footer artwork) is left untouched. */
async function drawBondLetter(companyCode, f) {
  var bytes = fs.readFileSync(bondTemplatePathForCompanyCode(companyCode));
  var pdfDoc = await PDFLibDocument.load(bytes);
  var page = pdfDoc.getPage(0);
  var pageWidth = page.getSize().width;
  var font = await pdfDoc.embedFont(StandardFonts.Helvetica);
  var size = 10;
  var lineHeight = 14;
  /* Two indent levels, matching the real template: the header block/"Dear .../"Yours sincerely"
     sit at the page margin (54pt); the numbered paragraphs are indented once (90pt); the course-
     info label/value block is indented again, with every colon lined up at a fixed x (198pt)
     regardless of label length, same as the original's tab-stopped "Name of Course\t: ..." runs. */
  var left = 54;
  var paraLeft = 90;
  var courseLabelX = 102;
  var courseValueX = 198;
  var right = pageWidth - 54;
  var col2 = 366;

  page.drawRectangle({ x: 36, y: 90, width: pageWidth - 72, height: 630, color: rgb(1, 1, 1) });

  var y = 685;
  function drawAt(x, text) {
    page.drawText(text, { x: x, y: y, size: size, font: font, color: rgb(0, 0, 0) });
    y -= lineHeight;
  }
  function drawLine(text) { drawAt(left, text); }
  function drawWrapped(x, maxWidth, text) {
    wrapTextToWidth(text, font, size, maxWidth).forEach(function (line) { drawAt(x, line); });
  }
  /* "Name of Course : <<[courseTitle]>>" — label at courseLabelX, value always starting at the
     fixed courseValueX (so all three colons line up), wrapping with a hanging indent to
     courseValueX if the value is too long to fit on one line. */
  function drawCourseInfoLine(label, value, valueX) {
    var vx = valueX || courseValueX;
    page.drawText(label + " :", { x: courseLabelX, y: y, size: size, font: font });
    var lines = wrapTextToWidth(String(value || ""), font, size, right - vx);
    if (!lines.length) y -= lineHeight; // empty value still takes its row
    lines.forEach(function (line, i) {
      page.drawText(line, { x: vx, y: y, size: size, font: font });
      y -= lineHeight;
    });
  }

  var paraGap = lineHeight * 0.75; // ~24pt between blocks, matching the real template
  var signoffGap = lineHeight * 4.5; // big gap between point 4 and "Yours sincerely"
  var createdDateGap = lineHeight * 1.75; // gap between createdDate and employeeFullName
  var dearGap = lineHeight * 1.75; // gap between department and "Dear ..."

  drawLine(f.createdDate);
  y -= createdDateGap;
  drawLine(f.employeeFullName);
  drawLine(f.occupationCode);
  drawLine(f.department);
  var privateLabel = "PRIVATE & CONFIDENTIAL";
  page.drawText(privateLabel, { x: right - font.widthOfTextAtSize(privateLabel, size), y: y + lineHeight * 3, size: size, font: font });
  y -= dearGap;
  drawLine("Dear " + f.employeeName + ",");
  y -= paraGap;
  bondLetterBlocks(f).forEach(function (block, i) {
    if (i > 0) y -= paraGap;
    if (block.table) {
      // Values start at the template's fixed column unless a longer HR-written label needs more room.
      var widest = Math.max.apply(null, block.table.map(function (r) { return font.widthOfTextAtSize(r[0] + " :", size); }));
      var valueX = Math.max(courseValueX, courseLabelX + widest + 8);
      block.table.forEach(function (r) { drawCourseInfoLine(r[0], r[1], valueX); });
      return;
    }
    block.lines.forEach(function (line) {
      if (line.trim()) drawWrapped(paraLeft, right - paraLeft, line);
      else y -= lineHeight;
    });
  });
  y -= signoffGap;
  drawLine("Yours sincerely");
  var ackY = y + lineHeight;
  page.drawText("Acknowledgement by:", { x: col2, y: ackY, size: size, font: font });

  /* Reserved slot for a signature (Annie Ong's on the left — no image on file, so it stays blank
     unless `hrSignaturePlaceholder` is set for the blank-template preview; the employee's drawn
     signature on the right when present) sits BETWEEN the "Yours sincerely"/"Acknowledgement by:"
     labels and the name/title/dept lines below — wide enough (57pt, matching the real template)
     that a signature image never overlaps either. Both columns use the same gap so they line up. */
  var SIGNATURE_SLOT = 57;
  var nameY = ackY - SIGNATURE_SLOT;
  if (f.hrSignaturePlaceholder) page.drawText(f.hrSignaturePlaceholder, { x: left, y: ackY - lineHeight * 2, size: size, font: font });
  if (f.employeeAckPlaceholder) page.drawText(f.employeeAckPlaceholder, { x: col2, y: ackY - lineHeight * 2, size: size, font: font });
  var signatory = f.bondHr || SETTINGS.bondHr;
  page.drawText(signatory.name || "", { x: left, y: nameY, size: size, font: font });
  page.drawText(signatory.title || "", { x: left, y: nameY - lineHeight, size: size, font: font });

  if (f.signature && f.signature.pngDataUrl) {
    try {
      var base64 = String(f.signature.pngDataUrl).split(",")[1] || "";
      var sigImg = await pdfDoc.embedPng(Buffer.from(base64, "base64"));
      var sigDims = sigImg.scaleToFit(130, SIGNATURE_SLOT - 8);
      page.drawImage(sigImg, { x: col2, y: nameY + (SIGNATURE_SLOT - sigDims.height) / 2, width: sigDims.width, height: sigDims.height });
    } catch (err) { /* signature image unavailable */ }
  }
  page.drawText(f.employeeFullName, { x: col2, y: nameY, size: size, font: font });
  page.drawText(f.occupationCode, { x: col2, y: nameY - lineHeight, size: size, font: font });
  page.drawText(f.department, { x: col2, y: nameY - lineHeight * 2, size: size, font: font });

  // Where the bond signatory signs (left slot) — kept in the PDF itself so HR's signature can be
  // stamped on at approval time without re-laying-out the letter (see stampHrSignatureOnBondPdf).
  var hrSigSlot = { x: left, y: nameY, h: SIGNATURE_SLOT };
  pdfDoc.setKeywords(["hrSigSlot:" + hrSigSlot.x + "," + hrSigSlot.y + "," + hrSigSlot.h]);

  var out = Buffer.from(await pdfDoc.save());
  out.hrSigSlot = hrSigSlot;
  /* The footer artwork starts at y=90 (see the white-out rectangle above) — flag wording long
     enough to run into it so the Settings page can refuse to save it. */
  out.overflowsFooter = (nameY - lineHeight * 2) < 92;
  return out;
}

/* Plain, unsigned bond agreement template — the actual merge fields, uninstantiated (same as
   what the source templates show before mail-merge), on the real letterhead for the given company
   code — so the "View Bond Agreement Template" link shows a faithful copy of the real HR document,
   not a placeholder. `draft` ({bondLetter, bondHr}, optional) renders unsaved Settings-page
   wording instead of the saved SETTINGS. */
function buildBondTemplatePdf(companyCode, draft) {
  return drawBondLetter(companyCode, {
    letter: draft && draft.bondLetter,
    bondHr: draft && draft.bondHr,
    createdDate: "<<[createdDate]>>",
    employeeFullName: "<<[employeeFullName]>>",
    occupationCode: "<<[occupationCode]>>",
    department: "<<[Department]>>",
    employeeName: "<<[employeeName]>>",
    courseStartDate: "<<[courseStartDate]>>",
    courseEndDate: "<<[courseEndDate]>>",
    courseTitle: "<<[courseTitle]>>",
    courseProvider: "<<[courseProvider]>>",
    courseFeePerPax: "<<[courseFeePerPax]>>",
    hrSignaturePlaceholder: "<<[HRSignature]>>",
    employeeAckPlaceholder: "<<[EmployeeLetterAcknowledgement]>>",
  });
}

/* Builds the actual signed record: the real bond letter on the employee's company-code letterhead
   with every merge field filled from the employee/course/registration data, plus the drawn
   signature (a PNG data URL from the client's canvas) embedded as an image — this whole PDF is
   what gets stored in etraining_bond_letter.signature_pdf, not just the raw signature image, so
   the signed document is self-contained and re-viewable on its own later. */
function buildSignedBondPdf(opts) {
  return drawBondLetter(opts.companyCode, {
    createdDate: new Date().toLocaleDateString("en-SG", { timeZone: "Asia/Singapore", day: "numeric", month: "long", year: "numeric" }),
    employeeFullName: opts.employeeName,
    occupationCode: opts.occupationCode || "",
    department: opts.department || "",
    employeeName: opts.employeeName,
    courseStartDate: opts.courseStartDate || "",
    courseEndDate: opts.courseEndDate || "",
    courseTitle: opts.courseTitle,
    courseProvider: opts.courseProvider || "",
    courseFeePerPax: "SGD " + opts.feePerPax,
    signature: { pngDataUrl: opts.signaturePngDataUrl, signedAt: opts.signedAt },
  });
}

/* HR countersignature: stamps the bond signatory's drawn signature (PNG data URL) into the left
   signature slot of an already employee-signed letter (stored data URL) and returns the new data
   URL. Slot position comes from the PDF's own "hrSigSlot:x,y,h" keyword; letters signed before
   that was recorded fall back to `fallbackSlot` (a re-layout of the same letter). */
async function stampHrSignatureOnBondPdf(pdfDataUrl, signaturePngDataUrl, fallbackSlot) {
  var pdfDoc = await PDFLibDocument.load(Buffer.from(String(pdfDataUrl).split(",")[1] || "", "base64"));
  var slot = null;
  var m = /hrSigSlot:([\d.]+),([\d.]+),([\d.]+)/.exec(pdfDoc.getKeywords() || "");
  if (m) slot = { x: parseFloat(m[1]), y: parseFloat(m[2]), h: parseFloat(m[3]) };
  if (!slot) slot = fallbackSlot;
  if (!slot) throw new Error("Bond letter signature slot unknown");
  var sigImg = await pdfDoc.embedPng(Buffer.from(String(signaturePngDataUrl).split(",")[1] || "", "base64"));
  var dims = sigImg.scaleToFit(130, slot.h - 8);
  pdfDoc.getPage(0).drawImage(sigImg, { x: slot.x, y: slot.y + (slot.h - dims.height) / 2, width: dims.width, height: dims.height });
  return "data:application/pdf;base64," + Buffer.from(await pdfDoc.save()).toString("base64");
}

/* Turns a stored bond-letter data URL ("data:application/pdf;base64,...", the etraining_bond_letter
   table's own storage format — see /api/registrations/:id/bond-signature.pdf, which decodes it
   the same way) into a nodemailer attachment. Returns [] (never null) so callers can always
   spread it into a mail's `attachments` array unconditionally. */
function bondPdfAttachmentFromDataUrl(dataUrl) {
  var base64 = String(dataUrl || "").split(",")[1] || "";
  return base64 ? [{ filename: "signed-bond-letter.pdf", content: base64, encoding: "base64" }] : [];
}
/* Same, for a raw PDF Buffer fresh off buildSignedBondPdf() (before it's been stored/encoded as
   a data URL) — used right at registration time, when the buffer is already in hand. */
function bondPdfAttachmentFromBuffer(buffer) {
  return buffer ? [{ filename: "signed-bond-letter.pdf", content: buffer }] : [];
}

// Same Gmail SMTP sender as the plg-ai-dev original (plg.notification@pontiacland.com) —
// `cmscheduler-smtp-password` secret duplicated into this project rather than referenced
// cross-project, per explicit request when this service was cloned into HRProj.
const SMTP_USER = process.env.SMTP_USER || "";
const smtpTransporter = nodemailer.createTransport({
  service: "gmail",
  auth: { user: SMTP_USER, pass: process.env.SMTP_PASSWORD || "" },
});
const WEBSITE_URL = "https://plg-e-training-227812054893.asia-southeast1.run.app/";

/* TEMPORARY, while these notification emails are being tested: redirects every recipient (the
   registrant, their manager, and HR) to this one inbox instead of the real people, so testing
   doesn't spam anyone. Set to "" (or delete this override and the emailRecipient() calls below)
   once testing is done and real recipients should start receiving these emails. */
// Always receives every email (a copy of everything, whoever the real recipient is).
const TEST_EMAIL_OVERRIDE = "nabil@pontiacland.com";
/* Real recipients who are allowed through during testing — they get an email ONLY when the real
   rule addresses it to them (e.g. Hwee Min as HR PIC, Angel's manager when Angel registers). */
const TEST_EMAIL_REAL_ALLOWED = ["angel.cheah@pontiacland.com", "lee.hweemin@pontiacland.com"];
function allowedRealRecipients(real) {
  return String(real || "").split(",")
    .map(function (e) { return e.trim().toLowerCase(); })
    .filter(function (e) { return e && TEST_EMAIL_REAL_ALLOWED.indexOf(e) !== -1; });
}
function emailRecipient(real) {
  if (!TEST_EMAIL_OVERRIDE) return real;
  var list = [TEST_EMAIL_OVERRIDE];
  allowedRealRecipients(real).forEach(function (e) { if (list.indexOf(e) === -1) list.push(e); });
  return list.join(", ");
}
// For CC: only allowed real recipients (TEST_EMAIL_OVERRIDE is already on the To line).
function emailCcRecipient(real) {
  if (!TEST_EMAIL_OVERRIDE) return real;
  var list = allowedRealRecipients(real);
  return list.length ? list.join(", ") : undefined;
}

// Escapes TEXT-type iCalendar field values per RFC 5545 3.3.11.
function icsEscapeText(value) {
  return String(value).replace(/\\/g, "\\\\").replace(/,/g, "\\,").replace(/;/g, "\\;").replace(/\n/g, "\\n");
}
function toIcsUtcStamp(ts) {
  return new Date(ts).toISOString().replace(/[-:]/g, "").split(".")[0] + "Z";
}
function nowIcsUtcStamp() {
  return new Date().toISOString().replace(/[-:]/g, "").split(".")[0] + "Z";
}

/* training.start_at/end_at are already true UTC instants (stored with an explicit +08:00
   offset at creation time), unlike cmscheduler's plain local date/slot strings — so no SGT
   math is needed here, just a straight ISO conversion. */
/* One {start, end} (ms) per training day: the per-day times when set (e.g. 16, 19, 22 Nov), else
   every day from the start date to the end date at the same times, else the single block. */
function icsSessions(training) {
  var startMs = new Date(training.start_at).getTime();
  var endMs = new Date(training.end_at).getTime();
  function at(date, hhmm) { return Date.parse(date + "T" + hhmm + ":00+08:00"); }
  var dayTimes = parseDayTimes(training.day_times);
  if (dayTimes) return dayTimes.map(function (d) { return { start: at(d.date, d.from), end: at(d.date, d.to) }; });
  var firstDate = toDateStr(training.start_at), lastDate = toDateStr(training.end_at);
  if (!firstDate || firstDate === lastDate) return [{ start: startMs, end: endMs }];
  var from = toTimeStr(training.start_at), to = toTimeStr(training.end_at);
  if (to <= from) return [{ start: startMs, end: endMs }]; // overnight session, not daily ones
  var out = [];
  for (var t = Date.parse(firstDate + "T00:00:00Z"); t <= Date.parse(lastDate + "T00:00:00Z") && out.length < 366; t += 86400000) {
    var date = new Date(t).toISOString().slice(0, 10);
    out.push({ start: at(date, from), end: at(date, to) });
  }
  return out;
}

/* Multi-day courses: one recurring event — day 1 as DTSTART/DTEND, the other days as RDATEs, plus
   a RECURRENCE-ID override for any day whose times differ from day 1 — so calendars show each
   training day instead of one block across the whole range. The days are also listed in the
   description for calendar apps that ignore RDATE. */
function buildTrainingIcsEvent(reg, training, attendeeEmail) {
  var uid = `${reg.id}@plg-e-training.pontiacland.com`;
  var stamp = nowIcsUtcStamp();
  var sessions = icsSessions(training);
  var first = sessions[0];
  var firstLen = first.end - first.start;
  function sgtLabel(ms) { var d = toSGT(ms); return d.toISOString().slice(0, 10) + " " + d.toISOString().slice(11, 16); }
  var description = sessions.length > 1
    ? "Training days:\n" + sessions.map(function (s) { return sgtLabel(s.start) + " - " + sgtLabel(s.end).slice(11); }).join("\n")
    : "";
  function eventLines(s, recurrenceId) {
    return [
      "BEGIN:VEVENT",
      `UID:${uid}`,
      `DTSTAMP:${stamp}`,
      recurrenceId ? `RECURRENCE-ID:${toIcsUtcStamp(recurrenceId)}` : null,
      `DTSTART:${toIcsUtcStamp(s.start)}`,
      `DTEND:${toIcsUtcStamp(s.end)}`,
      !recurrenceId && sessions.length > 1 ? `RDATE:${sessions.slice(1).map(function (x) { return toIcsUtcStamp(x.start); }).join(",")}` : null,
      `SUMMARY:${icsEscapeText(training.title)}`,
      description ? `DESCRIPTION:${icsEscapeText(description)}` : null,
      training.provider ? `LOCATION:${icsEscapeText(training.provider)}` : null,
      `ORGANIZER;CN=PLG E-Training:mailto:${SMTP_USER}`,
      `ATTENDEE;CN=${icsEscapeText(attendeeEmail)};ROLE=REQ-PARTICIPANT;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:${attendeeEmail}`,
      "STATUS:CONFIRMED",
      "SEQUENCE:0",
      "END:VEVENT",
    ];
  }
  var lines = ["BEGIN:VCALENDAR", "PRODID:-//PLG E-Training//EN", "VERSION:2.0", "METHOD:REQUEST"]
    .concat(eventLines(first, null));
  sessions.slice(1).forEach(function (s) {
    if (s.end - s.start !== firstLen) lines = lines.concat(eventLines(s, s.start));
  });
  return lines.concat(["END:VCALENDAR"]).filter(Boolean).join("\r\n");
}

/* "Course Fee" detail row — added to every email about a registration that needs a bond letter. */
function courseFeeRow(training) {
  var fee = Number(training && training.fee_per_pax) || 0;
  return ["Course Fee (incl. GST)", "SGD " + fee.toLocaleString("en-SG", { minimumFractionDigits: 2, maximumFractionDigits: 2 })];
}

/* Shared by every notification email below — same gradient-header/info-table/button layout,
   just a different subheading line and row set per call site. */
/* A ["__spacer__"] entry in `rows` renders as a blank gap row instead of a label/value pair —
   used to visually separate a trailing group (e.g. the HR email's "who approved it" rows) from
   the main course-detail rows above it. */
function renderBrandedEmailHtml(subheading, rows, buttonUrl, buttonLabel, extraHtml) {
  var rowsHtml = rows.map(function (pair) {
    if (pair[0] === "__spacer__") {
      return '<tr><td colspan="2" style="height:14px;padding:0;border:none;"></td></tr>';
    }
    return '<tr><td style="padding:8px 12px;color:#64748b;font-size:13px;border-bottom:1px solid #e5e7eb;white-space:nowrap;">' + pair[0] + '</td>' +
      '<td style="padding:8px 12px;color:#0f172b;font-size:13px;font-weight:600;border-bottom:1px solid #e5e7eb;">' + pair[1] + '</td></tr>';
  }).join("");

  return `
    <div style="font-family:Arial,Helvetica,sans-serif;max-width:560px;margin:0 auto;">
      <div style="background:linear-gradient(135deg,#14163a,#3d29b0);border-radius:16px;padding:32px 24px;text-align:center;">
        <img src="${WEBSITE_URL}pontiac_icon_white.png" width="36" height="43" alt="Pontiac Land" style="margin-bottom:12px;" />
        <div style="color:#ffffff;font-size:20px;font-weight:800;letter-spacing:0.05em;text-transform:uppercase;font-family:Arial,Helvetica,sans-serif;">
          PLG E-Training
        </div>
        <div style="color:#ffffff;font-size:15px;font-weight:700;line-height:1.4;margin-top:14px;">
          ${subheading}
        </div>
      </div>
      <table style="width:100%;border-collapse:collapse;margin-top:16px;">
        ${rowsHtml}
      </table>
      ${extraHtml || ""}
      <div style="text-align:center;margin-top:24px;">
        <a href="${buttonUrl || WEBSITE_URL}" style="display:inline-block;background:#3d29b0;color:#ffffff;font-size:13px;font-weight:700;text-decoration:none;padding:10px 24px;border-radius:8px;font-family:Arial,Helvetica,sans-serif;">
          ${buttonLabel || "Open PLG E-Training"}
        </a>
      </div>
    </div>
  `;
}

/* Deep-links the email button straight into the Pending My Approval view (read by index.html's
   checkViewLink(), same idea as the existing ?course= share-link deep link) instead of just the
   login/overview page, since both approval-request emails exist specifically to get the
   recipient onto that page. */
const MY_APPROVAL_URL = WEBSITE_URL + "?view=myapproval";

/* User 2026-12-01: every email shows dates as DD-MM-YYYY, course dates with (N-day). */
function emailDate(ts) { return ddmmyyyy(toDateStr(ts)); }
function courseDateTimeRows(training) { return rejectionDateTimeRows(training); }

/* Sent once a registration clears BOTH approval stages (HR is always the final stage — see
   the decision route below). Subject is deliberately just the course title, per explicit
   request, unlike cmscheduler's "New booking: <room> on <date>" style this layout borrows from. */
async function sendApprovalEmail(reg, training, attendeeEmail, opts) {
  if (!SMTP_USER || !attendeeEmail) return;

  // Attach the signed bond letter, if this registration has one on file — same lookup
  // /api/registrations/:id/bond-signature.pdf uses, just inline here for the email.
  var bondRes = await pool.query("SELECT signature_pdf FROM etraining_bond_letter WHERE registration_id = $1", [reg.id]);
  var attachments = bondPdfAttachmentFromDataUrl(bondRes.rows[0] && bondRes.rows[0].signature_pdf);
  var hasBond = attachments.length > 0;

  var courseRows = [["Course", training.title]]
    .concat(courseDateTimeRows(training))
    .concat([
      training.provider ? ["Provider", training.provider] : null,
      hasBond ? courseFeeRow(training) : null,
      training.description ? ["Description", training.description] : null,
    ]);
  // User 2026-12-01: employee's email shows Location and no Manager/HR Approved By/On rows.
  var employeeRows = courseRows.concat([training.location ? ["Location", training.location] : null]).filter(Boolean);
  var rows = courseRows
    .concat([
      ["__spacer__"],
      ["Manager Approved By", reg.hod_decision_by || ""],
      ["Manager Approved On", reg.hod_decision_at ? (emailDate(reg.hod_decision_at) + " " + toTimeStr(reg.hod_decision_at)) : ""],
      /* No HR row at all when the course was auto-approved under the skip-HR budget rule (no
         hr_decision_by on file) — showing "HR Approved By: (blank)" would misleadingly imply HR
         was involved when they weren't. */
      reg.hr_decision_by ? ["HR Approved By", reg.hr_decision_by] : null,
      reg.hr_decision_by ? ["HR Approved On", reg.hr_decision_at ? (emailDate(reg.hr_decision_at) + " " + toTimeStr(reg.hr_decision_at)) : ""] : null,
    ])
    .filter(Boolean);

  var html = renderBrandedEmailHtml(
    training.title + " has confirmed",
    employeeRows,
    WEBSITE_URL + "?course=" + encodeURIComponent(reg.id),
    "View Course in PLG E-Training"
  );

  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(attendeeEmail),
    subject: training.title,
    html: html,
    attachments: attachments,
    icalEvent: {
      method: "request",
      filename: "invite.ics",
      content: buildTrainingIcsEvent(reg, training, attendeeEmail),
    },
  });

  /* Every full approval (skip-HR or HR-approved): the department's HR PIC gets the same notice
     as a separate plain email — no calendar invite and no attachments, so it never lands on
     their calendar. */
  // User 2026-12-01: HR PIC approval copy no longer sent ("dont need more"); block kept disabled.
  if (false && opts && opts.hrCcEmail) {
    var emp = opts.employee;
    var ccRows = [["Course", training.title], ["Employee", emp && emp.name ? (emp.name + " (" + emp.email + ")") : attendeeEmail]].concat(rows.slice(1));
    await smtpTransporter.sendMail({
      from: `"PLG E-Training" <${SMTP_USER}>`,
      to: emailRecipient(opts.hrCcEmail),
      subject: ((emp && (emp.name || emp.email)) || attendeeEmail) + " - " + training.title + " Has been approved",
      html: renderBrandedEmailHtml("Course registration has been approved", ccRows, WEBSITE_URL + "?course=" + encodeURIComponent(reg.id), "View Course in PLG E-Training"),
    });
  }
}

/* Sent right after a new registration is created (either a direct "Register" on an open course,
   or the auto-registration inside POST /api/courses for a non-"Company" submission) — tells the
   employee's manager a request is waiting on them. No calendar invite here (nothing to attend
   yet, this is just an action request), unlike sendApprovalEmail above. */
/* User 2026-12-01: tell the manager when approving would take the employee over their annual
   training budget (same rule as willSkipHrForPendingCourse, minus the bond check). Returns rows
   for the email ([] when within budget) plus the flag. */
function sgdText(n) {
  return "SGD " + (Number(n) || 0).toLocaleString("en-SG", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
// Budget figures for one employee + course (course's year). Also sent to the approve dialog.
async function budgetInfoFor(training, employee) {
  var year = sgtYear(training.start_at);
  var fee = parseFloat(training.fee_per_pax) || 0;
  var budget = Number(occupationLimitsForEmployee(employee, year).budget) || 0;
  var used = await budgetUsedForEmployee(employee.email, year);
  // User 2026-12-01: a free course never shows the exceed-budget warning.
  var exceeds = fee > 0 && used + fee >= budget;
  return { year: year, fee: fee, budget: budget, used: used, exceeds: exceeds };
}
async function managerBudgetRows(training, employee) {
  try {
    var bi = await budgetInfoFor(training, employee);
    var year = bi.year, fee = bi.fee, budget = bi.budget, used = bi.used;
    if (!bi.exceeds) return { exceeds: false, rows: [] };
    var remaining = Math.max(0, budget - used);
    return {
      exceeds: true,
      rows: [
        ["__spacer__"],
        ["Budget Status", '<span style="color:#b91c1c;">Exceeds annual training budget</span>'],
        // User 2026-12-01: no Annual Budget / Budget Used / Over Budget By rows.
        ["Budget Remaining", sgdText(remaining)],
        ["This Course Fee", sgdText(fee) + " (incl. GST)"],
      ],
    };
  } catch (err) {
    console.error("Budget check for manager email failed:", err);
    return { exceeds: false, rows: [] };
  }
}

async function sendManagerPendingApprovalEmail(training, employee, bondAttachments) {
  if (!SMTP_USER || !employee) return;
  // Outside test mode, no manager on file means no real recipient to send to.
  if (!TEST_EMAIL_OVERRIDE && !employee.mgrEmail) return;
  var budgetInfo = await managerBudgetRows(training, employee);

  // bondAttachments carries the signed bond letter whenever this registration needed one.
  var bondRequired = !!(bondAttachments && bondAttachments.length);
  // User 2026-11-23: DD-MM-YYYY + "(N-day)" dates, "Course Synopsis", fee always shown.
  var fee = Number(training.fee_per_pax) || 0;
  var rows = [["Course", training.title], ["Employee", employee.name ? (employee.name + " (" + employee.email + ")") : employee.email]]
    .concat(rejectionDateTimeRows(training))
    .concat([
      training.provider ? ["Provider", training.provider] : null,
      ["Course Fees", "SGD " + fee.toLocaleString("en-SG", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " (incl. GST)"],
      training.description ? ["Course Synopsis", training.description] : null,
    ])
    .concat(budgetInfo.rows)
    .filter(Boolean);

  var who = employee.name || employee.email;
  var html = renderBrandedEmailHtml(
    "Please review the new training application submitted by " + who + "." + (bondRequired ? "<br>(Bond Letter Required)" : "") + (budgetInfo.exceeds ? "<br>(Exceed Budget)" : ""),
    rows, MY_APPROVAL_URL, "Review in PLG E-Training"
  );

  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(employee.mgrEmail),
    attachments: bondAttachments || [],
    subject: "Approval for a new training application submitted by " + who + (bondRequired ? " (Bond Letter Required)" : "") + (budgetInfo.exceeds ? " (Exceed Budget)" : ""),
    html: html,
  });
}

/* Sent once daily (see the Cloud Scheduler cron below) to a manager, one email PER COURSE that
   has one or more 'daily_recap' registrations still awaiting their decision — so a manager with
   pending requests across several different courses gets one recap per course, not one giant
   email mixing all of them together. `registrants` is [{employee, registeredAt}, ...], every
   employee (reporting to this manager) who registered for this one `training`. */
async function sendManagerDailyRecapEmail(mgrEmail, training, registrants) {
  if (!SMTP_USER || !mgrEmail || registrants.length === 0) return;

  var count = registrants.length;
  // User 2026-12-01: same template as sendManagerPendingApprovalEmail — DD-MM-YYYY + "(N-day)",
  // "Course Fees" always, "Course Synopsis"; heading/subject name the employee(s).
  var fee = Number(training.fee_per_pax) || 0;
  var rows = [["Course", training.title]]
    .concat(rejectionDateTimeRows(training))
    .concat([
      training.provider ? ["Provider", training.provider] : null,
      ["Course Fees", "SGD " + fee.toLocaleString("en-SG", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " (incl. GST)"],
      training.description ? ["Course Synopsis", training.description] : null,
    ])
    .filter(Boolean);
  var names = registrants.map(function (r) { return r.employee.name || r.employee.email; });
  var who = names.length > 1 ? names.slice(0, -1).join(", ") + " and " + names[names.length - 1] : names[0];
  var appWord = count === 1 ? "a new training application" : "new training applications";

  var rosterRowsHtml = registrants.map(function (r) {
    var name = r.employee.name || r.employee.email;
    var dept = r.employee.dept || "—";
    var registeredOn = emailDate(r.registeredAt) + " " + toTimeStr(r.registeredAt);
    return '<tr>' +
      '<td style="padding:8px 12px;color:#0f172b;font-size:13px;border-bottom:1px solid #e5e7eb;">' + name + '</td>' +
      '<td style="padding:8px 12px;color:#0f172b;font-size:13px;border-bottom:1px solid #e5e7eb;">' + dept + '</td>' +
      '<td style="padding:8px 12px;color:#0f172b;font-size:13px;border-bottom:1px solid #e5e7eb;white-space:nowrap;">' + registeredOn + '</td>' +
      '</tr>';
  }).join("");
  var rosterHtml = `
    <table style="width:100%;border-collapse:collapse;margin-top:20px;">
      <tr>
        <th style="text-align:left;padding:8px 12px;color:#64748b;font-size:12px;text-transform:uppercase;letter-spacing:0.04em;border-bottom:2px solid #e5e7eb;">Name</th>
        <th style="text-align:left;padding:8px 12px;color:#64748b;font-size:12px;text-transform:uppercase;letter-spacing:0.04em;border-bottom:2px solid #e5e7eb;">Department</th>
        <th style="text-align:left;padding:8px 12px;color:#64748b;font-size:12px;text-transform:uppercase;letter-spacing:0.04em;border-bottom:2px solid #e5e7eb;">Registered On</th>
      </tr>
      ${rosterRowsHtml}
    </table>
  `;

  var html = renderBrandedEmailHtml(
    "Please review the " + (count === 1 ? "new training application" : "new training applications") + " submitted by " + who + ".",
    rows,
    MY_APPROVAL_URL,
    "Review in PLG E-Training",
    rosterHtml
  );

  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(mgrEmail),
    // User 2026-12-01: no employee name(s) in the recap subject (heading still names them).
    subject: "Batch Approval: Approval for " + appWord,
    html: html,
  });
}

/* Repeat nudge to the manager/HOD for an 'immediate' registration still awaiting their decision
   (see sendManagerApprovalReminders — every 2 days once the course is under a month away, weekly
   before that). Same content as sendManagerPendingApprovalEmail, plus how long it has waited. */
async function sendManagerApprovalReminderEmail(training, employee, registeredAt) {
  if (!SMTP_USER || !employee) return;
  if (!TEST_EMAIL_OVERRIDE && !employee.mgrEmail) return;

  var rows = [["Course", training.title], ["Employee", employee.name ? (employee.name + " (" + employee.email + ")") : employee.email]]
    .concat(courseDateTimeRows(training))
    .concat([
      training.provider ? ["Provider", training.provider] : null,
      ["Requested On", emailDate(registeredAt)],
    ])
    .filter(Boolean);
  var budgetInfo = await managerBudgetRows(training, employee);
  rows = rows.concat(budgetInfo.rows);

  var who = employee.name || employee.email;
  var html = renderBrandedEmailHtml("Reminder: Need your approval<br>(" + who + " - " + training.title + ")" + (budgetInfo.exceeds ? "<br>(Exceed Budget)" : ""), rows, MY_APPROVAL_URL, "Review in PLG E-Training");

  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(employee.mgrEmail),
    subject: "Reminder: Approval Required - " + who + " - " + training.title + (budgetInfo.exceeds ? " (Exceed Budget)" : ""),
    html: html,
  });
}

/* Sent to the EMPLOYEE right after their manager/HOD approves (the normal, non-skip-HR path) —
   lets them know their manager has signed off and the request has now moved to HR. Distinct from
   sendHrPendingApprovalEmail (same trigger, but addressed to HR) and from the final
   sendApprovalEmail sent once HR also approves (or immediately, on the skip-HR budget path, where
   this intermediate email would be redundant and is deliberately not sent). */
async function sendManagerApprovedNotifyEmployeeEmail(training, employee, reg) {
  if (!SMTP_USER || !employee) return;

  var rows = [["Course", training.title]]
    .concat(courseDateTimeRows(training))
    .concat([training.provider ? ["Provider", training.provider] : null])
    .concat([
      ["__spacer__"],
      ["Manager Approved By", reg.hod_decision_by || ""],
      ["Manager Approved On", reg.hod_decision_at ? (emailDate(reg.hod_decision_at) + " " + toTimeStr(reg.hod_decision_at)) : ""],
    ])
    .filter(Boolean);

  var html = renderBrandedEmailHtml("Manager Approved - Awaiting HR Registration", rows, WEBSITE_URL + "?course=" + encodeURIComponent(reg.id), "View Course in PLG E-Training");

  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(employee.email),
    subject: "Manager Approved: " + training.title,
    html: html,
  });
}

/* Sent once the manager/HOD approves a registration — tells HR it's now their turn to decide.
   Always goes to exactly one person: whoever "HR to Approve" on course detail would show for
   this registration (see mapCourse()'s hrApprover field) — Lee Hwee Min normally, or Annie Ong
   for a bonded course (fee >= $1,200, signed bond letter on file). Never broadcast to the whole
   HR department. */
async function sendHrPendingApprovalEmail(reg, training, employee, isBonded) {
  if (!SMTP_USER) return;
  var recipient = isBonded ? SETTINGS.bondHr.email : hrPicForDept(employee && employee.dept).email;

  var rows = [
    ["Course", training.title],
    ["Employee", employee && employee.name ? (employee.name + " (" + employee.email + ")") : ((employee && employee.email) || "")],
  ]
    .concat(courseDateTimeRows(training))
    .concat([
      training.provider ? ["Provider", training.provider] : null,
      courseFeeRow(training), // user 2026-12-01: also on the over-budget email
      training.description ? ["Description", training.description] : null,
    ])
    .concat([
      ["__spacer__"],
      ["Manager Approved By", reg.hod_decision_by || ""],
      ["Manager Approved On", reg.hod_decision_at ? (emailDate(reg.hod_decision_at) + " " + toTimeStr(reg.hod_decision_at)) : ""],
    ])
    .filter(Boolean);

  // Reaches HR only when skip-HR didn't apply: a bond letter (→ bond signatory) or over budget.
  var hrWho = (employee && (employee.name || employee.email)) || "";
  var html = renderBrandedEmailHtml(
    // User 2026-12-01: bonded → "signature" wording; over-budget email unchanged.
    (isBonded ? "Need HR signature due to Bond Letter Required" : "Need HR approval due to Exceed Budget") + "<br>" + hrWho + " - " + training.title,
    rows, MY_APPROVAL_URL, "Review in PLG E-Training"
  );

  // isBonded above only says whether a bond letter exists (picks the recipient); fetch the
  // actual PDF here to attach it, same lookup sendApprovalEmail/the bond-signature route use.
  var attachments = [];
  if (isBonded) {
    var bondRes = await pool.query("SELECT signature_pdf FROM etraining_bond_letter WHERE registration_id = $1", [reg.id]);
    attachments = bondPdfAttachmentFromDataUrl(bondRes.rows[0] && bondRes.rows[0].signature_pdf);
  }

  // User 2026-12-01: over-budget request (not bonded) also CCs the HR PIC's own manager.
  var hrCc;
  if (!isBonded) {
    var picEmp = await findEmployeeByEmail(recipient).catch(function () { return null; });
    if (picEmp && picEmp.mgrEmail && picEmp.mgrEmail.toLowerCase() !== String(recipient || "").toLowerCase()) {
      hrCc = emailCcRecipient(picEmp.mgrEmail);
    }
  }
  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(recipient),
    cc: hrCc,
    attachments: attachments,
    subject: isBonded
      ? "HR Signature Required: " + hrWho + " - " + training.title + " (Bond Letter Required)"
      : "HR Approval Required: " + hrWho + " - " + training.title,
    html: html,
  });
}

/* External courses (user 2026-12-01): sent to the department HR PIC when a registration reaches
   "Awaiting HR Registration" — after the manager (within budget) or after HR's approval (over
   budget / bond letter). HR confirms the registration in Pending My Approval. */
async function sendHrRegistrationEmail(reg, training, employee) {
  if (!SMTP_USER) return;
  var recipient = hrPicForDept(employee && employee.dept).email;
  var who = (employee && (employee.name || employee.email)) || "";
  var rows = [
    ["Course", training.title],
    ["Employee", employee && employee.name ? (employee.name + " (" + employee.email + ")") : ((employee && employee.email) || "")],
  ]
    .concat(courseDateTimeRows(training))
    .concat([
      training.provider ? ["Provider", training.provider] : null,
      courseFeeRow(training),
      training.location ? ["Location", training.location] : null,
      training.course_link ? ["Course Link", '<a href="' + String(training.course_link).replace(/"/g, "&quot;") + '">' + training.course_link + "</a>"] : null,
      training.description ? ["Course Synopsis", training.description] : null,
    ])
    .concat([
      ["__spacer__"],
      ["Manager Approved By", reg.hod_decision_by || ""],
      ["Manager Approved On", reg.hod_decision_at ? (emailDate(reg.hod_decision_at) + " " + toTimeStr(reg.hod_decision_at)) : ""],
      reg.hr_decision_by ? ["HR Approved By", reg.hr_decision_by] : null,
      reg.hr_decision_by ? ["HR Approved On", reg.hr_decision_at ? (emailDate(reg.hr_decision_at) + " " + toTimeStr(reg.hr_decision_at)) : ""] : null,
    ])
    .filter(Boolean);
  var html = renderBrandedEmailHtml(
    "Need HR to confirm the registration<br>" + who + " - " + training.title,
    rows, MY_APPROVAL_URL, "Confirm Registration in PLG E-Training"
  );
  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(recipient),
    subject: "HR Registration Required: " + who + " - " + training.title,
    html: html,
  });
}

/* Sent once a registration is rejected, at EITHER stage (manager or HR) — tells the registrant,
   now CC'd to their manager (mgrEmail, looked up by the caller) so the manager stays in the loop
   even on an HR-stage rejection they weren't the one to make. No calendar invite, unlike
   sendApprovalEmail above (nothing to attend). A reason is now required at the point of rejection
   (see the Reject flow in index.html) and shown as its own row. */
/* 2026-11-23 (user): rejection email only — dates as DD-MM-YYYY with the number of training days,
   e.g. "03-12-2026 - 04-12-2026 (2-day)". Other emails keep courseDateTimeRows(). */
function ddmmyyyy(isoDate) {
  var m = String(isoDate || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? m[3] + "-" + m[2] + "-" + m[1] : String(isoDate || "");
}
function rejectionDateTimeRows(training) {
  var first = toDateStr(training.start_at), last = toDateStr(training.end_at);
  var days = icsSessions(training).length;
  var dayTimes = parseDayTimes(training.day_times);
  return [
    ["Date", (first === last ? ddmmyyyy(first) : ddmmyyyy(first) + " - " + ddmmyyyy(last)) + " (" + days + "-day)"],
    ["Time", dayTimes
      ? dayTimes.map(function (d) { return ddmmyyyy(d.date) + ": " + d.from + " - " + d.to; }).join("<br>")
      : toTimeStr(training.start_at) + " - " + toTimeStr(training.end_at)],
  ];
}

async function sendRejectionEmail(training, attendeeEmail, rejectedByName, rejectedStage, reason, managerEmail, regId) {
  if (!SMTP_USER || !attendeeEmail) return;

  var rejectedEmp = await findEmployeeByEmail(attendeeEmail).catch(function () { return null; });
  // Free text typed by the rejecter, so escaped (same as the withdrawal email's Remark).
  var safeRemark = String(reason || "")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
    .replace(/\n/g, "<br>");
  var empName = rejectedEmp && rejectedEmp.name;

  // Course / Employee / dates / Remark laid out like the withdrawal email (user, 2026-11-23).
  var rows = [["Course", training.title], ["Employee", empName ? (empName + " (" + attendeeEmail + ")") : attendeeEmail]]
    .concat(rejectionDateTimeRows(training))
    .concat([
      training.provider ? ["Provider", training.provider] : null,
      // Name only — no "(Manager)" / "(HR)" role suffix (user, 2026-11-05).
      ["Rejected By", rejectedByName || ""],
      ["Remark", safeRemark],
    ])
    .filter(Boolean);

  var heading = "Request for Course Registration on " + training.title + " has been Rejected";
  var html = renderBrandedEmailHtml(
    heading,
    rows,
    regId ? WEBSITE_URL + "?course=" + encodeURIComponent(regId) : undefined,
    "View Course in PLG E-Training"
  );

  var mail = {
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(attendeeEmail),
    subject: heading,
    html: html,
  };
  // CC the manager and (user 2026-12-01) the employee's department HR PIC.
  var hrPicEmail = hrPicForDept(rejectedEmp && rejectedEmp.dept).email;
  var ccReal = [managerEmail, hrPicEmail].filter(Boolean).join(", ");
  if (ccReal) {
    var cc = emailCcRecipient(ccReal);
    if (cc) mail.cc = cc;
  }
  await smtpTransporter.sendMail(mail);
}

/* Sent when an employee withdraws (from an approved course, or a request still pending approval) —
   tells their manager/HOD, with the remark the employee was required to enter. hrEmail (optional)
   is CC'd when the request was waiting on HR. The remark is free text from the user, so it's
   HTML-escaped before going into the email body. */
async function sendWithdrawalEmail(training, employee, remark, regId, wasPending, hrEmail) {
  if (!SMTP_USER || !employee) return;
  // Outside test mode, no manager on file means no real recipient to send to.
  if (!TEST_EMAIL_OVERRIDE && !employee.mgrEmail) return;

  var safeRemark = String(remark || "")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
    .replace(/\n/g, "<br>");

  // DD-MM-YYYY + "(N-day)", same as the rejection email (user, 2026-11-23).
  var rows = [["Course", training.title], ["Employee", employee.name ? (employee.name + " (" + employee.email + ")") : employee.email]]
    .concat(rejectionDateTimeRows(training))
    .concat([
      training.provider ? ["Provider", training.provider] : null,
      // User 2026-12-01: ONE withdrawal template for approved and pending requests alike.
      ["Status", "Withdrawn by Registrant"],
      ["Remark", safeRemark],
    ])
    .filter(Boolean);

  var heading = "Request for Course Registration on " + training.title + " has been Withdrawn";
  var html = renderBrandedEmailHtml(
    heading,
    rows,
    WEBSITE_URL + "?course=" + encodeURIComponent(regId),
    "View Course in PLG E-Training"
  );

  var mail = {
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(employee.mgrEmail),
    subject: heading,
    html: html,
  };
  // User 2026-12-01: always CC the department HR PIC (+ the HR approver it was waiting on, if different).
  var ccList = [hrPicForDept(employee.dept).email];
  if (hrEmail && ccList.indexOf(hrEmail) === -1) ccList.push(hrEmail);
  var cc = emailCcRecipient(ccList.filter(Boolean).join(", "));
  if (cc) mail.cc = cc;
  await smtpTransporter.sendMail(mail);
}

/* Sent to HR 2 months and 1 month before a MOM mandatory course's certificates expire (see
   /api/cron/mom-cert-reminders). `employees` = everyone on that course whose certificate expires
   on that date and who falls under this HR PIC. */
async function sendMomCertReminderEmail(hrEmail, row, stage, employees) {
  if (!SMTP_USER || !hrEmail || !employees.length) return;
  var whenText = stage === "2m" ? "2 months" : "1 month";
  var expiryDisplay = ddmmyyyy(row.expiry_str); // SGT calendar date YYYY-MM-DD → DD-MM-YYYY

  var rows = [["Course", row.title]]
    .concat([
      row.provider ? ["Provider", row.provider] : null,
      ["Course Completed On", emailDate(row.end_at)],
      ["Certificate Valid For", row.cert_validity_years + " year" + (Number(row.cert_validity_years) === 1 ? "" : "s")],
      ["Certificate Expires On", expiryDisplay],
    ])
    .filter(Boolean);

  var cell = 'padding:8px 12px;color:#0f172b;font-size:13px;border-bottom:1px solid #e5e7eb;';
  var head = 'text-align:left;padding:8px 12px;color:#64748b;font-size:12px;text-transform:uppercase;letter-spacing:0.04em;border-bottom:2px solid #e5e7eb;';
  var rosterHtml =
    '<table style="width:100%;border-collapse:collapse;margin-top:20px;">' +
      '<tr><th style="' + head + '">Name</th><th style="' + head + '">Department</th><th style="' + head + '">Email</th></tr>' +
      employees.map(function (e) {
        return '<tr><td style="' + cell + '">' + (e.name || e.email) + '</td><td style="' + cell + '">' + (e.dept || "—") + '</td><td style="' + cell + '">' + e.email + '</td></tr>';
      }).join("") +
    '</table>';

  var html = renderBrandedEmailHtml(
    "MOM mandatory certificate expiring in " + whenText,
    rows,
    WEBSITE_URL,
    "Open PLG E-Training",
    rosterHtml
  );

  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(hrEmail),
    subject: "MOM Certificate Expiring in " + whenText + ": " + row.title,
    html: html,
  });
}

/* Sent to the employee 1 month after a MOM mandatory course ends if they still haven't uploaded
   their certificate, then once a week until they do (cadence enforced by the
   /api/cron/mom-cert-reminders sweep, not here). Deep-links to course detail, where the
   Certificate upload card lives for a completed registration. */
async function sendCertUploadReminderEmail(reg) {
  if (!SMTP_USER || !reg.employee_email) return;

  var rows = [["Course", reg.title]]
    .concat(reg.provider ? [["Provider", reg.provider]] : [])
    .concat([["Course Completed On", emailDate(reg.end_at)]]);

  var html = renderBrandedEmailHtml(
    "Please Upload Your Certificate",
    rows,
    WEBSITE_URL + "?course=" + encodeURIComponent(reg.id),
    "Upload Certificate"
  );

  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(reg.employee_email),
    subject: "Reminder: Upload Your Certificate - " + reg.title,
    html: html,
  });
}

/* Sent the day after a course completes if the employee hasn't submitted the feedback survey yet,
   then every 2 days, at most 3 times (enforced by the cron endpoint's WHERE clause, not here) —
   each send carries a fresh 2-day deadline. Reuses the same
   ?course=<registrationId> deep link as the Share feature, since course detail is exactly where
   the survey prompt (openSurveyModal) already lives for a completed registration. */
async function sendSurveyReminderEmail(training, reg, deadline) {
  if (!SMTP_USER || !reg.employee_email) return;

  var rows = [["Course", training.title]]
    .concat(courseDateTimeRows(training))
    .concat([["Deadline", emailDate(deadline)]]);

  var html = renderBrandedEmailHtml(
    "Congrats on completing the course!<br>Please fill in the feedback form — we'd love your feedback.",
    rows,
    WEBSITE_URL + "?course=" + encodeURIComponent(reg.id),
    "Complete the Survey"
  );

  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(reg.employee_email),
    subject: "Reminder: Share Your Feedback - " + training.title,
    html: html,
  });
}

/* ---- Course-day reminders (2026-11-23) -------------------------------------------------------
   Every approved attendee gets two emails before the course's first day (SGT):
     '5wd' — 5 working days before (Mon–Fri, Singapore public holidays excluded)
     '1d'  — the calendar day before
   Run from the daily 09:00 survey-reminders cron. Dedup table etraining_course_reminder
   (registration_id, stage). The 5wd email is skipped when the registration was only approved on/after
   that day (they just got the approval email); a missed run is caught up on the next run inside the
   stage's window. */

// Fallback if data.gov.sg is unreachable (MOM "Public Holidays for 2026/2027", observed days included).
const SG_PUBLIC_HOLIDAYS_FALLBACK = [
  "2026-01-01", "2026-02-17", "2026-02-18", "2026-03-21", "2026-04-03", "2026-05-01", "2026-05-27",
  "2026-05-31", "2026-06-01", "2026-08-09", "2026-08-10", "2026-11-08", "2026-11-09", "2026-12-25",
  "2027-01-01", "2027-02-06", "2027-02-07", "2027-02-08", "2027-03-10", "2027-03-26", "2027-05-01",
  "2027-05-17", "2027-05-20", "2027-08-09", "2027-10-28", "2027-12-25",
];
var sgHolidayCache = { at: 0, set: null };

// Singapore public holidays from data.gov.sg collection 691 (MOM), cached 12 h, merged with the fallback list.
async function getSgPublicHolidays() {
  if (sgHolidayCache.set && Date.now() - sgHolidayCache.at < 12 * 3600 * 1000) return sgHolidayCache.set;
  var set = {};
  SG_PUBLIC_HOLIDAYS_FALLBACK.forEach(function (d) { set[d] = true; });
  try {
    var meta = await (await fetch("https://api-production.data.gov.sg/v2/public/api/collections/691/metadata")).json();
    var ids = (meta && meta.data && meta.data.collectionMetadata && meta.data.collectionMetadata.childDatasets) || [];
    for (var i = 0; i < ids.length; i++) {
      var r = await (await fetch("https://data.gov.sg/api/action/datastore_search?limit=100&resource_id=" + encodeURIComponent(ids[i]))).json();
      ((r && r.result && r.result.records) || []).forEach(function (rec) {
        if (/^\d{4}-\d{2}-\d{2}$/.test(String(rec.date || ""))) set[rec.date] = true;
      });
    }
  } catch (err) {
    console.error("SG public holiday fetch failed, using fallback list:", err);
  }
  sgHolidayCache = { at: Date.now(), set: set };
  return set;
}

function addDaysStr(dateStr, n) {
  var t = Date.parse(dateStr + "T00:00:00Z") + n * 86400000;
  return new Date(t).toISOString().slice(0, 10);
}

// The date n working days before dateStr (e.g. Mon 30 Nov 2026, n=5 → Mon 23 Nov).
function workingDaysBefore(dateStr, n, holidays) {
  var d = dateStr, counted = 0;
  while (counted < n) {
    d = addDaysStr(d, -1);
    var dow = new Date(d + "T00:00:00Z").getUTCDay();
    if (dow !== 0 && dow !== 6 && !holidays[d]) counted++;
  }
  return d;
}

async function sendCourseDayReminderEmail(row, stage) {
  if (!SMTP_USER || !row.employee_email) return;
  var training = { title: row.title, start_at: row.start_at, end_at: row.end_at, day_times: row.day_times };
  // User template 2026-11-23: same email for both stages. No location column exists yet, so
  // Location/Address = the course link (online courses) and is omitted otherwise.
  var rows = [["Course", training.title]]
    .concat(rejectionDateTimeRows(training))
    .concat(row.provider ? [["Provider", row.provider]] : [])
    .concat(row.location ? [["Location", row.location]] : []); // user 2026-12-01
  var first = toDateStr(training.start_at), last = toDateStr(training.end_at);
  var dateStr = ddmmyyyy(first) + (last && last !== first ? " - " + ddmmyyyy(last) : "");
  var heading = "This is a gentle reminder of the upcoming " + training.title + ".";
  var html = renderBrandedEmailHtml(heading, rows, WEBSITE_URL + "?course=" + encodeURIComponent(row.reg_id), "View Course");
  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(row.employee_email),
    subject: "Gentle Reminder | " + dateStr + " | " + training.title,
    html: html,
  });
}

async function sendCourseDayReminders() {
  var holidays = await getSgPublicHolidays();
  var due = await pool.query(
    `SELECT r.id AS reg_id, r.employee_email, t.title, t.start_at, t.end_at, t.day_times, t.provider,
            t.course_link, t.course_format, t.location,
            to_char((t.start_at AT TIME ZONE 'Asia/Singapore')::date, 'YYYY-MM-DD') AS start_date,
            to_char((COALESCE(r.hr_decision_at, r.hod_decision_at, r.created_at) AT TIME ZONE 'Asia/Singapore')::date, 'YYYY-MM-DD') AS approved_date,
            to_char((now() AT TIME ZONE 'Asia/Singapore')::date, 'YYYY-MM-DD') AS today,
            ARRAY(SELECT c.stage FROM etraining_course_reminder c WHERE c.registration_id = r.id) AS sent_stages
     FROM etraining_registration r
     JOIN etraining_training t ON t.id = r.training_id
     WHERE r.status = 'approved'
       AND r.training_id NOT LIKE 'mig-%'
       AND (t.start_at AT TIME ZONE 'Asia/Singapore')::date >  (now() AT TIME ZONE 'Asia/Singapore')::date
       AND (t.start_at AT TIME ZONE 'Asia/Singapore')::date <= (now() AT TIME ZONE 'Asia/Singapore')::date + 30`
  );

  var result = { checked: due.rows.length, sent5wd: 0, sent1d: 0 };
  for (var i = 0; i < due.rows.length; i++) {
    var row = due.rows[i];
    var sentStages = row.sent_stages || [];
    var dayBefore = addDaysStr(row.start_date, -1);
    var fiveWd = workingDaysBefore(row.start_date, 5, holidays);
    var stage = null;
    if (row.today >= dayBefore) {
      if (sentStages.indexOf("1d") === -1) stage = "1d";
    } else if (row.today >= fiveWd && sentStages.indexOf("5wd") === -1 && row.approved_date < fiveWd) {
      stage = "5wd";
    }
    if (!stage) continue;
    try {
      await sendCourseDayReminderEmail(row, stage);
      await pool.query(
        "INSERT INTO etraining_course_reminder (registration_id, stage) VALUES ($1, $2) ON CONFLICT DO NOTHING",
        [row.reg_id, stage]
      );
      if (stage === "1d") result.sent1d++; else result.sent5wd++;
      console.log("Course-day reminder " + stage + " sent: registration " + row.reg_id + ", course starts " + row.start_date + " (5wd=" + fiveWd + ")");
    } catch (err) {
      console.error("Course-day reminder (" + stage + ") failed for registration " + row.reg_id + ":", err);
    }
  }
  console.log("Course-day reminders: " + JSON.stringify(result) + ", holidays loaded: " + Object.keys(holidays).length);
  return result;
}

var REPORT_STATUS_LABELS = {
  completed: "Completed",
  registered: "Registered",
  pending: "Pending Approval",
  open: "Open for registration",
  rejected: "Rejected",
};
// Same short-form list as index.html's titleCase() — these stay all caps ("HR", "SVP").
const TITLE_CASE_ACRONYMS = ["HR", "IT", "SVP", "EVP", "VP", "AVP", "CEO", "CFO", "COO", "CTO", "CIO", "CHRO", "MD", "GM", "AGM", "DGM", "HOD", "PA", "EA", "PR", "QA", "QS", "ESG", "IR", "AV", "ICT", "USA", "UK", "PLG", "MPL", "MPPL", "PLPL"];
function titleCaseWords(s) {
  return String(s || "").toLowerCase().replace(/\b\w+/g, function (w) {
    var up = w.toUpperCase();
    return TITLE_CASE_ACRONYMS.indexOf(up) !== -1 ? up : w.charAt(0).toUpperCase() + w.slice(1);
  });
}

/* Department KPI hire cut-off (user 2026-12-02): VP and above (occupation code VP/SVP/EVP/CEO/DIR)
   hired after 30 Jun, everyone else hired after 30 Sep, are not counted in the Department KPI
   Summary — and are greyed in the Employee Training Summary. Same rule as index.html isKpiExcludedByHire(). */
var KPI_VP_AND_ABOVE = ["VP", "SVP", "EVP", "CEO", "DIR"];
var KPI_EXCLUDED_NOTE = "Grey rows = not counted in the Department KPI Summary (VP and above hired after 30 Jun, other staff hired after 30 Sep).";
function isKpiExcludedByHire(e) {
  var m = String((e && e.hiredDate) || "").trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return false;
  var yr = new Date().getFullYear();
  var vp = KPI_VP_AND_ABOVE.indexOf(String(e.jobCategory || "").trim().toUpperCase()) !== -1;
  var cutoff = vp ? new Date(yr, 5, 30, 23, 59, 59, 999) : new Date(yr, 8, 30, 23, 59, 59, 999);
  return new Date(+m[3], +m[2] - 1, +m[1]).getTime() > cutoff.getTime();
}
/* Greys the given sheet rows (excluded employees) after styleReportSheet/colourKpiCells — the
   YTD Target Achievement cell keeps its KPI colour — and adds the legend line under the table. */
function markKpiExcludedRows(ws, excludedRows, width, kpiCol, noteRow) {
  if (!excludedRows.length) return;
  excludedRows.forEach(function (r) {
    for (var c = 0; c < width; c++) {
      if (c === kpiCol) continue;
      var cell = ws[XLSX.utils.encode_cell({ r: r, c: c })];
      if (!cell) continue;
      var st = JSON.parse(JSON.stringify(cell.s || {}));
      st.fill = { patternType: "solid", fgColor: { rgb: "E5E7EB" } };
      st.font = Object.assign({}, st.font || {}, { italic: true, color: { rgb: "6B7280" } });
      cell.s = st;
    }
  });
  XLSX.utils.sheet_add_aoa(ws, [[KPI_EXCLUDED_NOTE]], { origin: { r: noteRow, c: 0 } });
  var note = ws[XLSX.utils.encode_cell({ r: noteRow, c: 0 })];
  if (note) note.s = { font: { name: "Calibri", sz: 9, italic: true, color: { rgb: "6B7280" } }, fill: { patternType: "solid", fgColor: { rgb: "E5E7EB" } } };
}

/* Builds the same two-sheet (Summary + Course Detail) workbook as the Report page's "Summary + Course Detail"
   export button, server-side, so the quarterly HOD email attachment matches what a HOD would get
   if they clicked Export themselves. Returns a Buffer suitable for a nodemailer attachment. */
// year: the report's year — KPI targets/budgets are that year's (settingsForYear).
function buildHodReportWorkbookBuffer(employees, registrations, year) {
  var wb = XLSX.utils.book_new();

  // Same columns/formatting as index.html's Employee Training Summary table + exportReportWorkbook.
  // Hour columns are plain numbers (no "hrs"), same as the page export.
  function hrs(h) { return Math.round((Number(h) || 0) * 10) / 10; }
  function sgd(n) { return "SGD " + (Math.round((Number(n) || 0) * 100) / 100).toLocaleString("en-SG"); }
  function pct(a, b) { return b ? Math.round((a / b) * 100) : 0; }

  /* Department KPI Summary on top — same rules as index.html reportDeptGroups(): staff hired
     after 30 Jun this year (hiredDate dd/mm/yyyy) are left out; budget = sum of members' budgets. */
  var byDept = {};
  employees.forEach(function (e) {
    if (isKpiExcludedByHire(e)) return;
    var key = e.dept || "";
    var d = byDept[key] || (byDept[key] = { dept: key, staff: 0, hours: 0, targetSum: 0, budget: 0, cost: 0 });
    d.staff += 1;
    d.hours += Number(e.completedHours) || 0;
    d.targetSum += targetHoursForEmployee(e, year);
    d.budget += occupationLimitsForEmployee(e, year).budget;
    // Department utilisation is pre-funding (full course fee), same as the Report page's table.
    d.cost += Number(e.preFundingCost) || 0;
  });
  var depts = Object.keys(byDept).map(function (k) { return byDept[k]; })
    .sort(function (a, b) { return (a.dept || "~").localeCompare(b.dept || "~"); });
  var summaryRows = [["Department KPI Summary"],
    ["Department", "No. of Staff", "YTD Total Training Hours", "YTD Avg Training Hours/Staff", "YTD Target Achievement", "Annual Training Hours Target/Staff", "Department Budget", "Budget Utilisation (incl. GST, Pre-Funding)"]];
  var tot = { staff: 0, hours: 0, targetSum: 0, budget: 0, cost: 0 };
  depts.forEach(function (d) {
    var avg = d.hours / d.staff, target = d.targetSum / d.staff;
    summaryRows.push([d.dept ? reportDeptLabel(d.dept) : "No department", d.staff, hrs(d.hours), hrs(avg), pct(avg, target) + "%", hrs(target), sgd(d.budget), sgd(d.cost) + " (" + pct(d.cost, d.budget) + "%)"]);
    ["staff", "hours", "targetSum", "budget", "cost"].forEach(function (k) { tot[k] += d[k]; });
  });
  var titleRows = [0], boldRows = [1];
  if (depts.length) {
    var tAvg = tot.hours / tot.staff, tTarget = tot.targetSum / tot.staff;
    boldRows.push(summaryRows.length);
    summaryRows.push(["Total", tot.staff, hrs(tot.hours), hrs(tAvg), pct(tAvg, tTarget) + "%", hrs(tTarget), sgd(tot.budget), sgd(tot.cost) + " (" + pct(tot.cost, tot.budget) + "%)"]);
  }
  summaryRows.push([]);
  titleRows.push(summaryRows.length);
  summaryRows.push(["Employee Training Summary"]);
  boldRows.push(summaryRows.length);
  summaryRows.push(["Employee", "Department", "Completed Courses", "YTD Total Training Hours", "Pending Hours", "YTD Target Achievement", "Annual Training Hours Target", "Budget", "Budget Utilisation (incl. GST, Pre-Funding)"]);
  var excludedRows = [];
  // Ordered by department, then employee name (user 2026-12-02).
  employees.slice().sort(function (a, b) {
    var da = a.dept ? reportDeptLabel(a.dept) : "~", db = b.dept ? reportDeptLabel(b.dept) : "~";
    return da.localeCompare(db) || String(a.name || "").localeCompare(String(b.name || ""));
  }).forEach(function (e) {
    if (isKpiExcludedByHire(e)) excludedRows.push(summaryRows.length);
    var targetHours = targetHoursForEmployee(e, year);
    var pctToTarget = targetHours ? Math.round((e.completedHours / targetHours) * 100) : 0;
    var budget = occupationLimitsForEmployee(e, year).budget;
    var cost = Math.round((Number(e.preFundingCost) || 0) * 100) / 100;
    var pctBudget = budget ? Math.round((cost / budget) * 100) : 0;
    summaryRows.push([e.name, reportDeptLabel(e.dept), e.completedCount, hrs(e.completedHours), hrs(e.pendingHours), pctToTarget + "%", hrs(targetHours), sgd(budget), sgd(cost) + " (" + pctBudget + "%)"]);
  });
  var summarySheet = XLSX.utils.aoa_to_sheet(summaryRows);
  styleReportSheet(summarySheet, summaryRows, titleRows, boldRows);
  colourKpiCells(summarySheet, summaryRows, boldRows);
  // Employee table: 9 columns, YTD Target Achievement is column 5.
  markKpiExcludedRows(summarySheet, excludedRows, 9, 5, summaryRows.length + 1);
  XLSX.utils.book_append_sheet(wb, summarySheet, "Summary");

  var courseRows = [["Employee", "Department", "Course Title", "Provider", "Status", "Start Date", "End Date", "Hours", "Course Fee (incl. GST, Pre-Funding)"]];
  registrations.forEach(function (c) {
    courseRows.push([c.name, reportDeptLabel(c.dept), c.title, c.provider, REPORT_STATUS_LABELS[c.status] || c.status, c.date, c.dateTo, c.hours, sgd(c.feePreFunding)]);
  });
  var courseSheet = XLSX.utils.aoa_to_sheet(courseRows);
  styleReportSheet(courseSheet, courseRows, [], [0], { autofilter: true });
  XLSX.utils.book_append_sheet(wb, courseSheet, "Course Detail");

  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
}

/* YTD Target Achievement colour, same as index.html's colourKpiCells/kpiBand: >=100% green,
   50-99% amber, <50% red. Run after styleReportSheet. A bold row containing the header starts a
   table; following non-empty rows (data and Total) are coloured until a blank row. */
var KPI_EXCEL_COLOURS = { good: { fill: "DCFCE7", font: "15803D" }, mid: { fill: "FEF3C7", font: "B45309" }, low: { fill: "FEE2E2", font: "B91C1C" } };
function colourKpiCells(ws, rows, boldRows) {
  var isBold = {};
  (boldRows || []).forEach(function (r) { isBold[r] = true; });
  var col = -1;
  rows.forEach(function (row, r) {
    row = row || [];
    if (!row.length) { col = -1; return; }
    var hIdx = row.indexOf("YTD Target Achievement");
    if (isBold[r] && hIdx > -1) { col = hIdx; return; }
    if (col < 0) return;
    var m = /^(-?\d+(?:\.\d+)?)%$/.exec(String(row[col] == null ? "" : row[col]).trim());
    if (!m) return;
    var cell = ws[XLSX.utils.encode_cell({ r: r, c: col })];
    if (!cell) return;
    var pct = parseFloat(m[1]);
    var c = KPI_EXCEL_COLOURS[pct >= 100 ? "good" : (pct >= 50 ? "mid" : "low")];
    var st = JSON.parse(JSON.stringify(cell.s || {}));
    st.fill = { patternType: "solid", fgColor: { rgb: c.fill } };
    st.font = Object.assign({}, st.font || {}, { bold: true, color: { rgb: c.font } });
    st.alignment = Object.assign({}, st.alignment || {}, { horizontal: "center" });
    cell.s = st;
  });
}

/* Report-style look for an exported sheet (xlsx-js-style) — same as index.html's styleReportSheet.
   rows = the sheet's array of arrays; titleRows = table title rows; boldRows = header rows (the
   first bold row after a title / at the top) and Total rows (any later bold row in that table).
   Titles become a bold navy heading across the table; headers navy with white text; data rows
   bordered and zebra-striped (numbers, SGD and % right-aligned, dates centred); Total rows shaded
   and bold. Columns are sized to their content. opts.autofilter adds a filter on the first table. */
function styleReportSheet(ws, rows, titleRows, boldRows, opts) {
  var NAVY = "14163A", ACCENT = "3D29B0", LINE = "D5D8E2", ZEBRA = "F4F5FA", TOTAL = "E9E6FB";
  var FONT = "Calibri";
  var thin = function (rgb) { return { style: "thin", color: { rgb: rgb } }; };
  var box = function (rgb) { return { top: thin(rgb), bottom: thin(rgb), left: thin(rgb), right: thin(rgb) }; };
  var isTitle = {}, isBold = {};
  (titleRows || []).forEach(function (r) { isTitle[r] = true; });
  (boldRows || []).forEach(function (r) { isBold[r] = true; });
  var merges = [], rowMeta = [], widths = [], headerRow = null, width = 0, zebra = 0, firstTable = null;
  function cellAt(r, c) {
    var ref = XLSX.utils.encode_cell({ r: r, c: c });
    if (!ws[ref]) ws[ref] = { t: "s", v: "" };
    return ws[ref];
  }
  function alignFor(v) {
    if (typeof v === "number") return "right";
    var s = String(v == null ? "" : v);
    if (/^SGD\s/.test(s) || /%\)?$/.test(s)) return "right";
    if (/^\d{4}-\d{2}-\d{2}$/.test(s) || /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(s)) return "center";
    return "left";
  }
  function fit(c, len) { widths[c] = Math.max(widths[c] || 0, len); }
  rows.forEach(function (row, r) {
    row = row || [];
    if (isTitle[r]) {
      width = Math.max(1, (rows[r + 1] || []).length);
      headerRow = null;
      cellAt(r, 0).s = { font: { name: FONT, bold: true, sz: 14, color: { rgb: NAVY } }, alignment: { vertical: "center" } };
      if (width > 1) merges.push({ s: { r: r, c: 0 }, e: { r: r, c: width - 1 } });
      rowMeta[r] = { hpt: 26 };
      return;
    }
    if (!row.length) { headerRow = null; rowMeta[r] = { hpt: 12 }; return; }
    if (isBold[r] && headerRow === null) {
      headerRow = r; width = row.length; zebra = 0;
      if (firstTable === null) firstTable = { header: r, width: width, last: r };
      for (var hc = 0; hc < width; hc++) {
        cellAt(r, hc).s = {
          font: { name: FONT, bold: true, sz: 10, color: { rgb: "FFFFFF" } },
          fill: { patternType: "solid", fgColor: { rgb: NAVY } },
          alignment: { horizontal: "center", vertical: "center", wrapText: true },
          border: box(NAVY),
        };
        fit(hc, Math.ceil(String(row[hc] == null ? "" : row[hc]).length / 1.7) + 2);
      }
      rowMeta[r] = { hpt: 34 };
      return;
    }
    var isTotal = isBold[r];
    var w = Math.max(width, row.length);
    for (var c = 0; c < w; c++) {
      var v = row[c];
      var border = box(LINE);
      if (isTotal) border.top = { style: "medium", color: { rgb: ACCENT } };
      var fillRgb = isTotal ? TOTAL : (zebra % 2 ? ZEBRA : null);
      var st = {
        font: { name: FONT, sz: 10, bold: !!isTotal, color: { rgb: isTotal ? NAVY : "1F2937" } },
        alignment: { horizontal: alignFor(v), vertical: "center" },
        border: border,
      };
      if (fillRgb) st.fill = { patternType: "solid", fgColor: { rgb: fillRgb } };
      var cell = cellAt(r, c);
      if (typeof v === "number") cell.z = Number.isInteger(v) ? "#,##0" : "#,##0.0";
      cell.s = st;
      fit(c, String(v == null ? "" : v).length + 2);
    }
    rowMeta[r] = { hpt: 18 };
    if (!isTotal) zebra++;
    if (firstTable && headerRow === firstTable.header) firstTable.last = r;
  });
  ws["!cols"] = widths.map(function (wch) { return { wch: Math.min(Math.max(wch || 8, 10), 48) }; });
  ws["!rows"] = rowMeta;
  if (merges.length) ws["!merges"] = (ws["!merges"] || []).concat(merges);
  var lastRow = Math.max(0, rows.length - 1), lastCol = Math.max(0, widths.length - 1);
  ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: lastRow, c: lastCol } });
  if (opts && opts.autofilter && firstTable) {
    ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: firstTable.header, c: 0 }, e: { r: firstTable.last, c: firstTable.width - 1 } }) };
  }
}

/* Months covered by the HOD report update: Jan up to the month just ended (SGT), e.g. "Jan – Feb 2027";
   the 1 Jan run covers the whole previous year ("Jan – Dec 2026"). */
function hodReportPeriodLabel() {
  var MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  var parts = new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Singapore", year: "numeric", month: "numeric" })
    .formatToParts(new Date(Date.now() - 86400000));
  var year = parts.filter(function (p) { return p.type === "year"; })[0].value;
  var month = Number(parts.filter(function (p) { return p.type === "month"; })[0].value);
  return (month === 1 ? "Jan" : "Jan – " + MONTHS[month - 1]) + " " + year;
}

/* Sent every 2 months (see the Cloud Scheduler job below) to every HOD, with their team's training
   summary + course history attached as a real .xlsx (not a link — HODs review this offline). */
async function sendHodReportEmail(hod, workbookBuffer, departments) {
  if (!SMTP_USER || !hod.email) return;

  var period = hodReportPeriodLabel();
  var html = renderBrandedEmailHtml(
    "Training Report Update<br>" + period,
    [["Department", departments && departments.length ? departments.join(", ") : (hod.dept ? titleCaseWords(hod.dept) : "—")], ["Period", period + " (Year to Date)"]],
    WEBSITE_URL + "?view=report",
    "Open Report in PLG E-Training"
  );

  await smtpTransporter.sendMail({
    from: `"PLG E-Training" <${SMTP_USER}>`,
    to: emailRecipient(hod.email),
    subject: "Training Report Update (" + period + ")", // user 2026-12-01: no "- <name>'s Team"
    html: html,
    attachments: [
      {
        filename: "training-report-" + period.replace(/\s*–\s*/g, "-").replace(/\s+/g, "-") + ".xlsx",
        content: workbookBuffer,
        contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      },
    ],
  });
}

const oauthClient = new OAuth2Client(GOOGLE_CLIENT_ID);

/* Cloud Scheduler calls POST /api/cron/survey-reminders using an OIDC identity token for this
   project's default compute service account. This Cloud Run service is fully public (allUsers
   has roles/run.invoker, no IAP — see the login-gate notes elsewhere), so the route has to check
   this itself rather than relying on Cloud Run/IAM to block unauthenticated callers. Verified the
   same way Google Sign-In tokens are in /api/whoami (oauthClient.verifyIdToken), just against a
   different expected identity/audience. */
const CRON_SERVICE_ACCOUNT = "plg-e-training-run@hr-proj888.iam.gserviceaccount.com";
async function isAuthorizedCronRequest(req) {
  var match = String(req.headers["authorization"] || "").match(/^Bearer\s+(.+)$/i);
  if (!match) return false;
  try {
    var ticket = await oauthClient.verifyIdToken({ idToken: match[1], audience: WEBSITE_URL });
    var payload = ticket.getPayload();
    return !!(payload && payload.email === CRON_SERVICE_ACCOUNT && payload.email_verified);
  } catch (err) {
    return false;
  }
}

const pool = new Pool({
  host: process.env.SQL_HOST,
  user: process.env.SQL_USER,
  password: process.env.SQL_PASSWORD,
  database: process.env.SQL_DB_NAME,
  connectionTimeoutMillis: 10000,
});
pool.on("error", (err) => {
  console.error("Unexpected error on idle SQL pool client:", err);
});

/* Local fallback used if the employee sheet is unreachable for any reason. */
var LOCAL_EMPLOYEES = [
  { name: "Muhammad Nabil Hifzhan", email: "nabil@pontiacland.com", title: "PROGRAMMER", dept: "INNOVATION", mgr: "Lee Yong Qin", mgrEmail: "", isManager: false }
];

/* Employee identity/role source of truth: the "GlobalEmployeeList" Google Sheet (columns:
   employeeFullName, email, occupationCode, Department, reportingManager, managerEmail, ...),
   not the Postgres etraining_employee table (that table is sparsely populated and caused real
   HOD/HR accounts to resolve as "no employee found"). Read via the Cloud Run service account's
   Viewer access (no key file needed) through Application Default Credentials. */
const EMPLOYEE_SHEET_ID = "18gzhBOkCQx19QTNO-hN1MO360HPpWFhTP1xiDfxl-H0";
const sheetsAuth = new GoogleAuth({ scopes: ["https://www.googleapis.com/auth/spreadsheets.readonly"] });

/* PLG Learning Google Calendar — every "Company" course HR adds (status='open') is put on this
   shared calendar automatically, and kept in sync when HR edits it. Uses domain-wide delegation
   (Workspace admin authorised this service account for the https://www.googleapis.com/auth/calendar scope) acting as
   GCAL_SUBJECT, a pontiacland.com account that can edit the calendar — so the calendar never has
   to be shared outside the domain. Keyless: the runtime service account signs its own JWT via
   the IAM Credentials API (it has Token Creator on itself), no key file anywhere. Best-effort:
   a calendar failure is logged and never blocks saving the course. GCAL_SUBJECT unset = off. */
const GCAL_CALENDAR_ID = process.env.GCAL_CALENDAR_ID || "c_0aa03cf30c54fdf58308235e18e32f29b750d51cee94d76326d895b6d716581f@group.calendar.google.com";
const GCAL_SUBJECT = (process.env.GCAL_SUBJECT || "").trim();
const GCAL_SERVICE_ACCOUNT = process.env.GCAL_SERVICE_ACCOUNT || "plg-e-training-run@hr-proj888.iam.gserviceaccount.com";
const iamCredentialsAuth = new GoogleAuth({ scopes: ["https://www.googleapis.com/auth/cloud-platform"] });
var gcalTokenCache = null;
async function getCalendarAccessToken() {
  if (gcalTokenCache && gcalTokenCache.expiresAt > Date.now() + 60 * 1000) return gcalTokenCache.token;
  var now = Math.floor(Date.now() / 1000);
  var client = await iamCredentialsAuth.getClient();
  var signed = await client.request({
    url: "https://iamcredentials.googleapis.com/v1/projects/-/serviceAccounts/" + encodeURIComponent(GCAL_SERVICE_ACCOUNT) + ":signJwt",
    method: "POST",
    data: { payload: JSON.stringify({
      iss: GCAL_SERVICE_ACCOUNT, sub: GCAL_SUBJECT, scope: "https://www.googleapis.com/auth/calendar",
      aud: "https://oauth2.googleapis.com/token", iat: now, exp: now + 3600,
    }) },
  });
  var tokRes = await fetch("https://oauth2.googleapis.com/token", {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer", assertion: signed.data.signedJwt }),
  });
  var tok = await tokRes.json();
  if (!tokRes.ok) throw new Error("Calendar token exchange failed: " + JSON.stringify(tok));
  gcalTokenCache = { token: tok.access_token, expiresAt: Date.now() + (tok.expires_in || 3600) * 1000 };
  return tok.access_token;
}
function calendarEventForTraining(t) {
  var details = [
    t.description || "",
    t.provider ? "Provider: " + t.provider : "",
    t.course_link ? "Course link: " + t.course_link : "",
    "Register in PLG E-Training: " + WEBSITE_URL + "?course=" + encodeURIComponent(t.id),
  ].filter(Boolean).join("\n\n");
  return {
    summary: t.title || "Training",
    description: details,
    location: t.provider || "",
    start: { dateTime: new Date(t.start_at).toISOString(), timeZone: "Asia/Singapore" },
    end: { dateTime: new Date(t.end_at).toISOString(), timeZone: "Asia/Singapore" },
    extendedProperties: { private: { plgTrainingId: String(t.id) } },
  };
}
/* Creates (no gcal_event_id yet) or updates the calendar event for one Company course and
   stores the event id on the training row. Only status='open' courses go on the calendar. */
async function syncCompanyCourseToCalendar(trainingId) {
  if (!GCAL_SUBJECT) return;
  try {
    var r = await pool.query("SELECT * FROM etraining_training WHERE id = $1", [trainingId]);
    var t = r.rows[0];
    if (!t || t.status !== "open") return;
    var token = await getCalendarAccessToken();
    var base = "https://www.googleapis.com/calendar/v3/calendars/" + encodeURIComponent(GCAL_CALENDAR_ID) + "/events";
    var body = JSON.stringify(calendarEventForTraining(t));
    var headers = { Authorization: "Bearer " + token, "Content-Type": "application/json" };
    var res = t.gcal_event_id
      ? await fetch(base + "/" + encodeURIComponent(t.gcal_event_id), { method: "PATCH", headers: headers, body: body })
      : null;
    if (!res || res.status === 404 || res.status === 410) {
      // No event yet, or it was deleted from the calendar by hand — (re)create it.
      res = await fetch(base, { method: "POST", headers: headers, body: body });
    }
    var data = await res.json();
    if (!res.ok) throw new Error("Calendar API " + res.status + ": " + JSON.stringify(data));
    if (data.id !== t.gcal_event_id) await pool.query("UPDATE etraining_training SET gcal_event_id = $2 WHERE id = $1", [trainingId, data.id]);
    console.log("PLG Learning calendar: " + (t.gcal_event_id ? "updated" : "added") + " event for " + trainingId);
  } catch (err) {
    console.error("PLG Learning calendar sync failed for " + trainingId + ":", err.message || err);
  }
}
var employeeSheetCache = { rows: null, fetchedAt: 0 };
var EMPLOYEE_SHEET_TTL_MS = 5 * 60 * 1000;

async function fetchEmployeeSheetRows() {
  var now = Date.now();
  if (employeeSheetCache.rows && (now - employeeSheetCache.fetchedAt) < EMPLOYEE_SHEET_TTL_MS) {
    return employeeSheetCache.rows;
  }

  var client = await sheetsAuth.getClient();
  var tokenResp = await client.getAccessToken();
  var token = typeof tokenResp === "string" ? tokenResp : tokenResp.token;

  var metaRes = await fetch(
    "https://sheets.googleapis.com/v4/spreadsheets/" + EMPLOYEE_SHEET_ID + "?fields=sheets.properties.title",
    { headers: { Authorization: "Bearer " + token } }
  );
  if (!metaRes.ok) throw new Error("Sheets metadata request failed: " + metaRes.status);
  var meta = await metaRes.json();
  var tabName = meta.sheets && meta.sheets[0] && meta.sheets[0].properties && meta.sheets[0].properties.title;
  if (!tabName) throw new Error("Could not resolve employee sheet tab name.");

  var valuesRes = await fetch(
    "https://sheets.googleapis.com/v4/spreadsheets/" + EMPLOYEE_SHEET_ID + "/values/" + encodeURIComponent(tabName),
    { headers: { Authorization: "Bearer " + token } }
  );
  if (!valuesRes.ok) throw new Error("Sheets values request failed: " + valuesRes.status);
  var body = await valuesRes.json();
  var grid = body.values || [];
  if (grid.length < 2) {
    employeeSheetCache = { rows: [], fetchedAt: now };
    return [];
  }

  var header = grid[0].map(function (h) { return String(h || "").trim(); });
  var colIndex = {};
  header.forEach(function (h, i) { colIndex[h] = i; });

  var rows = grid
    .slice(1)
    .map(function (r) {
      return {
        email: String(r[colIndex["email"]] || "").trim().toLowerCase(),
        name: String(r[colIndex["employeeFullName"]] || "").trim(),
        title: String(r[colIndex["occupationCode"]] || "").trim(),
        dept: String(r[colIndex["Department"]] || "").trim(),
        mgr: String(r[colIndex["reportingManager"]] || "").trim(),
        mgrEmail: String(r[colIndex["managerEmail"]] || "").trim().toLowerCase(),
        status: String(r[colIndex["employmentStatus"]] || "").trim(),
        companyCode: String(r[colIndex["companyCode"]] || "").trim(),
        hiredDate: String(r[colIndex["hiredDate"]] || "").trim(),
        displayName: String(r[colIndex["employeeDisplayName"]] || "").trim(),
        jobCategory: String(r[colIndex["jobCategory"]] || "").trim().toUpperCase(),
      };
    })
    // Active AND Inactive employees (Inactive ones keep their training history). Skip blank and
    // shared placeholder emails (e.g. mpplnoemail@ — dozens of people on one address).
    .filter(function (e) { return e.email && e.email.indexOf("noemail") === -1; });
  // One row per email: the Sheet repeats some (re-hires, shared mailboxes) — the Active row wins,
  // otherwise the first one listed.
  var byEmail = {};
  rows = rows.filter(function (e) {
    var prev = byEmail[e.email];
    var active = e.status.toUpperCase().indexOf("INACTIVE") === -1;
    if (!prev) { byEmail[e.email] = { row: e, active: active }; return true; }
    if (active && !prev.active) { Object.assign(prev.row, e); prev.active = true; }
    return false;
  });

  employeeSheetCache = { rows: rows, fetchedAt: now };
  return rows;
}

/* Employee identity/role source of truth is now this table, not the live Sheet — see the
   "disconnect from the sheet" migration below fetchEmployeeSheetRows(). Named distinctly from the
   old, long-abandoned `etraining_employee` table (see the historical comment above
   fetchEmployeeSheetRows for why that one was dropped in favor of the sheet) so this fresh sync
   never collides with or inherits that table's stale rows/old column names. */
async function findEmployeeByEmail(email) {
  var target = String(email || "").toLowerCase();
  var res = await pool.query(
    `SELECT email, name, title, dept, mgr, mgr_email, role_override, company_code, status, display_name, job_category FROM etraining_employee_directory WHERE email = $1`,
    [target]
  );
  var emp = res.rows[0];
  if (!emp) return null;
  var mgrRes = await pool.query(
    // Only Active reports make someone a manager (Inactive employees are in the directory too).
    `SELECT 1 FROM etraining_employee_directory WHERE mgr_email = $1 AND COALESCE(status, '') NOT ILIKE '%INACTIVE%' LIMIT 1`,
    [target]
  );
  return {
    name: emp.name,
    email: emp.email,
    title: emp.title,
    dept: emp.dept,
    mgr: emp.mgr,
    mgrEmail: emp.mgr_email,
    isHr: String(emp.dept || "").toUpperCase() === "HUMAN RESOURCES",
    isManager: mgrRes.rowCount > 0,
    roleOverride: emp.role_override || "",
    companyCode: emp.company_code || "",
    status: emp.status || "",
    displayName: emp.display_name || "",
    jobCategory: emp.job_category || "",
  };
}

/* Full employee directory from the DB table, shaped to match what collectDownline()/the
   /api/report scoping loop already expect (camelCase mgrEmail) — replaces the old
   fetchEmployeeSheetRows() call sites below now that the table is the source of truth. */
async function getEmployeeDirectory() {
  var res = await pool.query(
    `SELECT email, name, title, dept, mgr, mgr_email, hired_date, status, status_changed_at, company_code, job_category, ms_orc FROM etraining_employee_directory`
  );
  return res.rows.map(function (r) {
    return {
      email: r.email, name: r.name, title: r.title, dept: r.dept, mgr: r.mgr, mgrEmail: r.mgr_email, hiredDate: r.hired_date || "",
      status: r.status || "", statusChangedAt: r.status_changed_at, companyCode: r.company_code || "", jobCategory: r.job_category || "",
      msOrc: r.ms_orc || "",
    };
  });
}

/* Interns and temps (employment status "... - Intern" / "... - Temp", or occupation code INTERN)
   are left out of the Report and the Employee List page, per explicit request. */
function isInternOrTemp(e) {
  var s = String((e && e.status) || "").toUpperCase();
  return /\b(INTERN|TEMP|TEMPORARY)\b/.test(s) || String((e && e.jobCategory) || "").toUpperCase() === "INTERN";
}

/* Report page + quarterly HOD report: a report for year Y lists only Active people who had joined by Y
   (hired_date). Inactive employees are never listed, per explicit request — not even for the year
   they left — and neither are interns/temps. Unknown hired date = no lower limit. */
function hiredYearOf(e) {
  var s = String(e.hiredDate || "").trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/) || s.match(/^(\d{4})-\d{2}-\d{2}/);
  if (!m) return null;
  return Number(m[3] || m[1]);
}
function isReportEligibleForYear(e, year) {
  var hired = hiredYearOf(e);
  if (hired && hired > year) return false;
  if (isInternOrTemp(e)) return false;
  return String(e.status || "").toUpperCase().indexOf("INACTIVE") === -1;
}

/* One-time-ish sync FROM the Sheet INTO etraining_employee_directory — the only place in this
   app that still calls fetchEmployeeSheetRows()/talks to the Sheets API at request-serving time.
   Run automatically once at boot if the table is empty (so this deploy bootstraps it), and
   available afterward as an HR-triggered manual re-sync (POST /api/employees/sync) for when new
   people join — normal operation (every other read) never touches the Sheet.
   Deliberately ADDITIVE ONLY: inserts rows for emails not already in the directory, and never
   updates or deletes an existing row. The directory is now the editable source of truth (HR can
   edit a user's details directly via PUT /api/employees/:email), so re-syncing must never clobber
   a manual edit or resurrect/remove someone HR has deliberately changed.
   Exception: company_code. It's sourced from the Sheet's `companyCode` column but wasn't tracked
   here until after ~291 employees were already synced, so existing rows never got a value. To
   backfill those without risking a future overwrite of an HR edit, a re-sync also fills
   company_code for any existing row that's still blank — never touches a row that already has
   one, whether from the Sheet or a manual edit.
   Exception: status. Employment status always follows the Sheet (joins/leavers), so a re-sync
   updates it on existing rows whenever the Sheet's non-blank value differs. status_changed_at
   follows the same rule as PUT /api/employees/:email: becoming Inactive stamps now() (the Sheet
   has no leaving date), staying Inactive keeps it, Active clears it. */
async function syncEmployeesFromSheet() {
  var rows = await fetchEmployeeSheetRows();
  /* Guard against a transient Sheets hiccup (empty/near-empty response) — an implausibly small
     result next to a real ~291-person roster is almost certainly a fetch failure, not reality. */
  if (rows.length < 10) {
    throw new Error("Sheet returned only " + rows.length + " employee rows — refusing to sync (looks like a transient failure, not a real roster).");
  }
  var existingRes = await pool.query(`SELECT email, status FROM etraining_employee_directory`);
  var existingEmails = {};
  var existingStatus = {};
  existingRes.rows.forEach(function (r) { existingEmails[r.email] = true; existingStatus[r.email] = r.status || ""; });

  var added = 0;
  var statusUpdated = 0;
  for (var i = 0; i < rows.length; i++) {
    var e = rows[i];
    if (!e.email) continue;
    if (existingEmails[e.email]) {
      if (e.status && e.status !== existingStatus[e.email]) {
        await pool.query(
          `UPDATE etraining_employee_directory
           SET status = $1,
               status_changed_at = CASE
                 WHEN $1 ILIKE '%INACTIVE%' THEN
                   CASE WHEN status ILIKE '%INACTIVE%' THEN status_changed_at ELSE now() END
                 ELSE NULL
               END
           WHERE email = $2`,
          [e.status, e.email]
        );
        statusUpdated++;
      }
      if (e.companyCode) {
        await pool.query(
          `UPDATE etraining_employee_directory SET company_code = $1 WHERE email = $2 AND (company_code IS NULL OR company_code = '')`,
          [e.companyCode, e.email]
        );
      }
      // Same blank-only backfill as company_code above — hired_date wasn't tracked before this
      // column existed, so existing rows need it filled in without risking an HR edit overwrite.
      if (e.hiredDate) {
        await pool.query(
          `UPDATE etraining_employee_directory SET hired_date = $1 WHERE email = $2 AND (hired_date IS NULL OR hired_date = '')`,
          [e.hiredDate, e.email]
        );
      }
      // Same blank-only backfill for display_name (Sheet's employeeDisplayName — used only for the
      // avatar initials, never shown in the Employee List).
      if (e.displayName) {
        await pool.query(
          `UPDATE etraining_employee_directory SET display_name = $1 WHERE email = $2 AND (display_name IS NULL OR display_name = '')`,
          [e.displayName, e.email]
        );
      }
      if (e.jobCategory) {
        await pool.query(
          `UPDATE etraining_employee_directory SET job_category = $1 WHERE email = $2 AND (job_category IS NULL OR job_category = '')`,
          [e.jobCategory, e.email]
        );
      }
      continue;
    }
    await pool.query(
      /* Inactive: the Sheet has no leaving date, so status_changed_at = their last approved
         course's end (or long ago) — the Report shows an Inactive person only in the year it falls in. */
      `INSERT INTO etraining_employee_directory (email, name, title, dept, mgr, mgr_email, status, company_code, hired_date, display_name, job_category, status_changed_at)
       VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11,
         CASE WHEN $7 ILIKE '%INACTIVE%' THEN COALESCE(
           (SELECT max(t.end_at) FROM etraining_registration r JOIN etraining_training t ON t.id = r.training_id
             WHERE lower(r.employee_email) = $1 AND r.status = 'approved'),
           '2000-01-01'::timestamptz) END)
       ON CONFLICT (email) DO NOTHING`,
      [e.email, e.name, e.title, e.dept, e.mgr, e.mgrEmail, e.status, e.companyCode, e.hiredDate, e.displayName, e.jobCategory]
    );
    added++;
  }
  return { added: added, statusUpdated: statusUpdated };
}

/* Fills display_name (blank rows only) from the Sheet's employeeDisplayName — run in the
   background at boot while any row is still blank, so existing employees get it without HR
   having to press Sync. Touches nothing else (unlike syncEmployeesFromSheet, adds no one). */
async function backfillDisplayNamesFromSheet() {
  var blankRes = await pool.query(`SELECT COUNT(*)::int AS n FROM etraining_employee_directory WHERE display_name IS NULL OR display_name = ''`);
  if (blankRes.rows[0].n === 0) return 0;
  var rows = await fetchEmployeeSheetRows();
  var filled = 0;
  for (var i = 0; i < rows.length; i++) {
    var e = rows[i];
    if (!e.email || !e.displayName) continue;
    var r = await pool.query(
      `UPDATE etraining_employee_directory SET display_name = $1 WHERE email = $2 AND (display_name IS NULL OR display_name = '')`,
      [e.displayName, e.email]
    );
    filled += r.rowCount;
  }
  return filled;
}
/* Same blank-only backfill for job_category (Sheet's jobCategory = Employee List "Occupation Code"). */
async function backfillJobCategoriesFromSheet() {
  var blankRes = await pool.query(`SELECT COUNT(*)::int AS n FROM etraining_employee_directory WHERE job_category IS NULL OR job_category = ''`);
  if (blankRes.rows[0].n === 0) return 0;
  var rows = await fetchEmployeeSheetRows();
  var filled = 0;
  for (var i = 0; i < rows.length; i++) {
    var e = rows[i];
    if (!e.email || !e.jobCategory) continue;
    var r = await pool.query(
      `UPDATE etraining_employee_directory SET job_category = $1 WHERE email = $2 AND (job_category IS NULL OR job_category = '')`,
      [e.jobCategory, e.email]
    );
    filled += r.rowCount;
  }
  return filled;
}

/* Only the employees whose manager is managerEmail — scopes manager-stage approvals. */
function directReportsOf(rows, managerEmail) {
  var m = String(managerEmail || "").toLowerCase();
  return rows.filter(function (e) { return String(e.mgrEmail || "").toLowerCase() === m; });
}

/* Full reporting downline (direct reports, their reports, and so on down to the lowest grade),
   not just direct reports — used to scope the Report page for a HOD. Guards against cycles via
   `seen` in case the sheet ever has a manager loop. */
function collectDownline(rows, rootEmail) {
  var byManager = {};
  rows.forEach(function (e) {
    if (!e.mgrEmail) return;
    if (!byManager[e.mgrEmail]) byManager[e.mgrEmail] = [];
    byManager[e.mgrEmail].push(e);
  });
  var result = [];
  var seen = {};
  var queue = [rootEmail];
  while (queue.length > 0) {
    var email = queue.shift();
    var directs = byManager[email] || [];
    directs.forEach(function (e) {
      if (seen[e.email]) return;
      seen[e.email] = true;
      result.push(e);
      queue.push(e.email);
    });
  }
  return result;
}

/* An explicit HR-set role_override ("user"/"hod"/"hr") always wins, including over the dept-based
   HR rule and the automatic is-manager-via-mgr_email detection — lets HR grant HR/HOD access to
   someone whose dept isn't literally "HUMAN RESOURCES" or who manages a team not fully represented
   in this directory (e.g. contractors), or strip HOD from someone who technically has a report but
   shouldn't see Report/Approval. No override ("") falls back to the original automatic rule:
   dept "HUMAN RESOURCES" -> hr, has a direct report -> hod, else user. This is the LABEL shown in
   the Employee List's Role column and used for the quarterly HOD-report cron's recipient list —
   deliberately left untouched (per explicit request) even when role_override="user" is masking a
   real manager; see canApproveEmployee() below for the separate access rule that no longer respects
   that mask. */
/* "admin" (shown as "Dept Admin"; set only via role_override) = a normal employee who can also add "Company" courses to
   the catalog (POST /api/courses forCompany). Approval access still comes from canApproveEmployee. */
const ROLE_OVERRIDES = ["user", "hod", "hr", "admin"];
function roleOverrideOf(v) { return ROLE_OVERRIDES.indexOf(v) !== -1 && v !== "user" ? v : "user"; }
function roleForEmployee(emp) {
  if (ROLE_OVERRIDES.indexOf(emp.roleOverride) !== -1) return emp.roleOverride;
  if (emp.isHr || String(emp.dept || "").toUpperCase() === "HUMAN RESOURCES") return "hr";
  if (emp.isManager) return "hod";
  return "user";
}

/* Per explicit request: whether someone can actually USE Pending My Approval / Report is a
   separate question from their displayed role_override label (roleForEmployee() above, left
   untouched on purpose — the Employee List's Role column must keep showing "User" for these people).
   Anyone who really appears as someone else's mgr_email gets access regardless of what their
   role_override says (fixes the Add/Edit User form silently defaulting new/edited records to an
   explicit "user" override, which used to permanently mask real-manager status). role="hr" or
   role="hod" (via roleForEmployee, including an explicit override) still grants access as before. */
function canApproveEmployee(emp) {
  // An Inactive employee never has approval access, regardless of role/role_override/manager
  // status — fixes angel.cheah (Inactive, role_override "hr") still seeing the shared HR "Pending
  // My Approval" queue (GET /api/approvals' HR branch has no per-user scoping — any role="hr"
  // employee sees every company-wide pending-at-HR-stage registration) even though she shouldn't
  // be acting as HR anymore. Checked first/separately from roleForEmployee() since that label is
  // deliberately left showing "HR"/"HOD" in the Employee List regardless (see its own comment).
  if (String(emp.status || "").toUpperCase().indexOf("INACTIVE") !== -1) return false;
  var role = roleForEmployee(emp);
  return role === "hr" || role === "hod" || !!emp.isManager;
}

/* Report page access (2026-11-24, user): approvers as before, plus an Active "Dept Admin" (role "admin"), who
   sees their own department + every MPPL (company_code) employee — see reportScopeRows(). */
function canViewReport(emp) {
  if (canApproveEmployee(emp)) return true;
  if (String(emp.status || "").toUpperCase().indexOf("INACTIVE") !== -1) return false;
  return roleForEmployee(emp) === "admin";
}
function reportScopeRows(directoryRows, requester) {
  var role = roleForEmployee(requester);
  if (role === "hr") return directoryRows;
  var me = String(requester.email || "").toLowerCase();
  var rows = canApproveEmployee(requester) ? collectDownline(directoryRows, me) : [];
  if (role === "admin") {
    var myDept = String(requester.dept || "").trim().toUpperCase();
    var seen = {};
    rows.forEach(function (e) { seen[e.email] = true; });
    directoryRows.forEach(function (e) {
      if (seen[e.email]) return;
      var sameDept = myDept && String(e.dept || "").trim().toUpperCase() === myDept;
      var mppl = String(e.companyCode || "").trim().toUpperCase() === "MPPL";
      if (sameDept || mppl) { seen[e.email] = true; rows.push(e); }
    });
  }
  return rows;
}

async function resolveEmployee(email, payload) {
  try {
    var emp = await findEmployeeByEmail(email);
    if (emp) return emp;
  } catch (err) {
    console.error("DB lookup unavailable, using fallback:", err.message);
  }
  var local = LOCAL_EMPLOYEES.filter(function (e) { return e.email.toLowerCase() === email; })[0];
  if (local) return local;
  return { name: payload.name || email, email: email, title: "", dept: "", mgr: "", mgrEmail: "", isManager: false };
}

const app = express();
app.use(express.json());
// Cloud Run also serves this app on a second *.a.run.app hostname. The sign-in is kept in
// localStorage, which browsers keep per hostname, so page loads on any other host are sent to
// WEBSITE_URL's host — otherwise a link copied from one host asks for sign-in on the other.
// API/cron calls are left alone.
const CANONICAL_HOST = new URL(WEBSITE_URL).host;
app.use(function (req, res, next) {
  const host = req.headers.host || "";
  if (req.method !== "GET" || req.path.indexOf("/api/") === 0 || !/\.run\.app$/i.test(host) || host === CANONICAL_HOST) return next();
  res.redirect(301, "https://" + CANONICAL_HOST + req.originalUrl);
});
// Browsers/bookmarks that ask for /favicon.ico get the square navy P mark.
app.get("/favicon.ico", function (req, res) { res.type("image/png").sendFile(path.join(__dirname, "favicon_navy.png")); });
app.use(express.static(path.join(__dirname), { extensions: ["html"] }));
// Keeps SETTINGS fresh across Cloud Run instances (cron routes included) — see loadSettings().
app.use("/api", function (req, res, next) {
  refreshSettingsIfStale().then(function () { next(); }, function () { next(); });
});

app.post("/api/whoami", async function (req, res) {
  try {
    var credential = req.body && req.body.credential;
    if (!credential) return res.status(400).json({ ok: false, error: "Missing credential" });

    var ticket = await oauthClient.verifyIdToken({ idToken: credential, audience: GOOGLE_CLIENT_ID });
    var payload = ticket.getPayload();
    var email = (payload.email || "").toLowerCase();
    var domain = email.split("@")[1];

    if (!payload.email_verified || domain !== ALLOWED_DOMAIN) {
      return res.status(403).json({ ok: false, error: "Please sign in with your @" + ALLOWED_DOMAIN + " account." });
    }

    var emp = await resolveEmployee(email, payload);

    return res.json({
      ok: true,
      email: emp.email,
      name: emp.name,
      title: emp.title,
      dept: emp.dept,
      mgr: emp.mgr,
      mgrEmail: emp.mgrEmail,
      companyCode: emp.companyCode || "",
      displayName: emp.displayName || "",
      jobCategory: emp.jobCategory || "",
      role: roleForEmployee(emp),
      canApprove: canApproveEmployee(emp),
      canViewReport: canViewReport(emp)
    });
  } catch (err) {
    console.error(err);
    return res.status(401).json({ ok: false, error: "Sign-in verification failed." });
  }
});

/* Re-reads the signed-in employee's own profile (same fields as /api/whoami) so a restored browser
   session picks up directory changes — e.g. a new display name — without signing out. Uses the
   same X-User-Email header as every other route. */
app.get("/api/me", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });
    var emp = await findEmployeeByEmail(user.email);
    if (!emp) return res.status(404).json({ ok: false, error: "No employee found." });
    return res.json({
      ok: true,
      email: emp.email,
      name: emp.name,
      title: emp.title,
      dept: emp.dept,
      mgr: emp.mgr,
      mgrEmail: emp.mgrEmail,
      companyCode: emp.companyCode || "",
      displayName: emp.displayName || "",
      jobCategory: emp.jobCategory || "",
      role: roleForEmployee(emp),
      canApprove: canApproveEmployee(emp),
      canViewReport: canViewReport(emp)
    });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to look up employee." });
  }
});

app.post("/api/login-as", async function (req, res) {
  try {
    var key = (req.body && req.body.key) || "";
    if (key !== LOGIN_AS_KEY) {
      return res.status(403).json({ ok: false, error: "Invalid testing key." });
    }
    var targetEmail = String((req.body && req.body.email) || "").toLowerCase();
    if (!targetEmail) return res.status(400).json({ ok: false, error: "Email is required." });

    var emp = await findEmployeeByEmail(targetEmail);
    if (!emp) return res.status(404).json({ ok: false, error: "No employee found with that email." });

    return res.json({
      ok: true,
      email: emp.email,
      name: emp.name,
      title: emp.title,
      dept: emp.dept,
      mgr: emp.mgr,
      mgrEmail: emp.mgrEmail,
      companyCode: emp.companyCode || "",
      displayName: emp.displayName || "",
      jobCategory: emp.jobCategory || "",
      role: roleForEmployee(emp),
      canApprove: canApproveEmployee(emp),
      canViewReport: canViewReport(emp)
    });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to look up employee." });
  }
});

async function getRequestUser(req) {
  var email = String(req.header("X-User-Email") || "").toLowerCase();
  if (!email) return null;
  var emp = null;
  try { emp = await findEmployeeByEmail(email); } catch (err) { /* fall through to LOCAL_EMPLOYEES */ }
  if (!emp) emp = LOCAL_EMPLOYEES.filter(function (e) { return e.email.toLowerCase() === email; })[0];
  return { email: email, name: (emp && emp.name) || email };
}

/* All timestamps are shown to users in Singapore time (UTC+8, no DST) regardless of the
   viewing browser's own timezone. Storage stays true UTC; this is purely a display-side
   conversion applied at read time (see also the explicit "+08:00" suffix used when writing
   user-supplied local date/time strings in POST /api/courses). */
var SGT_OFFSET_MS = 8 * 60 * 60 * 1000;
function toSGT(ts) { return ts ? new Date(new Date(ts).getTime() + SGT_OFFSET_MS) : null; }
function toDateStr(ts) { var d = toSGT(ts); return d ? d.toISOString().slice(0, 10) : ""; }
function toTimeStr(ts) { var d = toSGT(ts); return d ? d.toISOString().slice(11, 16) : ""; }
function toIsoMinute(ts) { var d = toSGT(ts); return d ? d.toISOString().slice(0, 16) : undefined; }

/* Duration = (days spanned) x (daily time-of-day span), same logic the create-course form
   uses client-side. A straight end-minus-start would overcount overnight gaps for multi-day
   trainings that run the same hours each day (e.g. 09:00-17:00 across two days is 16 hours,
   not the 32-hour raw span between the two timestamps). Computed on SGT-shifted components so
   day boundaries land on the calendar day the user actually meant. */
function computeHoursFromRange(startAt, endAt, noLunch) {
  if (!startAt || !endAt) return 0;
  var d1 = toSGT(startAt);
  var d2 = toSGT(endAt);
  var day1 = Date.UTC(d1.getUTCFullYear(), d1.getUTCMonth(), d1.getUTCDate());
  var day2 = Date.UTC(d2.getUTCFullYear(), d2.getUTCMonth(), d2.getUTCDate());
  var days = Math.max(1, Math.round((day2 - day1) / 86400000) + 1);
  var fromMinutes = d1.getUTCHours() * 60 + d1.getUTCMinutes();
  var toMinutes = d2.getUTCHours() * 60 + d2.getUTCMinutes();
  var perDayHours = (toMinutes - fromMinutes) / 60;
  // Lunch break: a day that spans the whole 12:00–13:00 (SGT) hour counts 1 hr less — same rule
  // as index.html's computeHours().
  if (!noLunch && fromMinutes <= 12 * 60 && toMinutes >= 13 * 60) perDayHours -= 1;
  if (perDayHours < 0) perDayHours = 0;
  return Math.round(perDayHours * days * 10) / 10;
}

/* Per-day times (etraining_training.day_times): [{date:"YYYY-MM-DD", from:"HH:MM", to:"HH:MM"}],
   one entry per calendar day from start to end date. NULL = every day runs the same hours (the
   start_at/end_at times), which is still the case for every single-day course and every course
   created before this existed. Only stored when at least one day differs — see courseRange(). */
var HHMM_RE = /^([01]\d|2[0-3]):[0-5]\d$/;
function parseDayTimes(v) {
  if (typeof v === "string") { try { v = JSON.parse(v); } catch (e) { return null; } }
  if (!Array.isArray(v) || v.length === 0) return null;
  // Same times every day on consecutive days = a uniform schedule: never shown/emailed as a per-day
  // list. Non-consecutive sessions (migrated AppSheet runs, e.g. 23 May + 17 Jun) keep the list, or
  // hours/dates would cover every calendar day in between.
  var uniform = v.every(function (d) { return d && d.from === v[0].from && d.to === v[0].to; });
  var consecutive = v.every(function (d, i) {
    return i === 0 || (Date.parse(d.date + "T00:00:00Z") - Date.parse(v[i - 1].date + "T00:00:00Z")) === 86400000;
  });
  return uniform && consecutive ? null : v;
}
function hhmmToMinutes(s) { var p = String(s).split(":"); return Number(p[0]) * 60 + Number(p[1]); }
function dayTimesHours(dayTimes, noLunch) {
  var total = 0;
  dayTimes.forEach(function (d) {
    var from = hhmmToMinutes(d.from), to = hhmmToMinutes(d.to);
    var h = (to - from) / 60;
    if (!noLunch && from <= 12 * 60 && to >= 13 * 60) h -= 1; // same lunch rule as computeHoursFromRange
    if (h > 0) total += h;
  });
  return Math.round(total * 10) / 10;
}
/* Hours for a training row — per-day times when it has them, otherwise the uniform range. */
function computeTrainingHours(training, reg) {
  // Migrated AppSheet courses keep the old Excel TrainingHours. A registrant whose Excel hours differ from
  // the rest of the run has its own override — only while the course one is still set (cleared on reschedule).
  var ov = training && training.hours_override;
  if (ov !== null && ov !== undefined && ov !== "") {
    var rov = reg && reg.hours_override;
    if (rov !== null && rov !== undefined && rov !== "") return parseFloat(rov) || 0;
    return parseFloat(ov) || 0;
  }
  // The lunch rule only applies to courses submitted in this app — never to migrated AppSheet ones ("mig-").
  var noLunch = /^mig-/.test(String((training && training.id) || ""));
  var dt = parseDayTimes(training && training.day_times);
  return dt ? dayTimesHours(dt, noLunch) : computeHoursFromRange(training.start_at, training.end_at, noLunch);
}
/* Start/end instants + validated per-day times from an Add/Edit Course body. b.dayTimes lists the
   days the course is held, in date order, first = dateFrom and last = dateTo; days in between may be
   left out (e.g. 15–20 Oct held on 15, 17, 18). Each needs from < to — anything invalid is ignored and
   the course falls back to b.timeFrom/b.timeTo every day. The list is stored when the times differ
   or days are skipped; start_at/end_at come from the first day's start and the last day's end. */
var YMD_RE = /^\d{4}-\d{2}-\d{2}$/;
function courseRange(b) {
  var dayTimes = null;
  var list = b.dayTimes;
  if (Array.isArray(list) && b.dateFrom && b.dateTo && b.dateTo > b.dateFrom && list.length >= 2 && list.length <= 366) {
    var ok = list.every(function (item, i) {
      return item && YMD_RE.test(item.date) && !isNaN(Date.parse(item.date + "T00:00:00Z")) &&
        item.date >= b.dateFrom && item.date <= b.dateTo && (i === 0 || item.date > list[i - 1].date) &&
        HHMM_RE.test(item.from) && HHMM_RE.test(item.to) && item.to > item.from;
    }) && list[0].date === b.dateFrom && list[list.length - 1].date === b.dateTo;
    if (ok) {
      var out = list.map(function (item) { return { date: item.date, from: item.from, to: item.to }; });
      // parseDayTimes drops a uniform list of consecutive days — store null for that case too.
      dayTimes = parseDayTimes(out);
    }
  }
  var timeFrom = dayTimes ? dayTimes[0].from : (b.timeFrom || "09:00");
  var timeTo = dayTimes ? dayTimes[dayTimes.length - 1].to : (b.timeTo || "17:00");
  var startAt = (b.dateFrom || "") + "T" + timeFrom + ":00+08:00";
  var endAt = (b.dateTo || b.dateFrom || "") + "T" + timeTo + ":00+08:00";
  return {
    startAt: startAt,
    endAt: endAt,
    dayTimes: dayTimes,
    dayTimesJson: dayTimes ? JSON.stringify(dayTimes) : null,
    hours: computeTrainingHours({ start_at: startAt, end_at: endAt, day_times: dayTimes }),
  };
}

/* Same query as the skip-HR budget check in the manager-approve handler below — extracted so a
   course's predicted skip-HR outcome can also be shown BEFORE the manager has actually approved
   it (see willSkipHrForPendingCourse), not just reconstructed after the fact from a finalized
   registration's missing hr_decision_at.
   Counts every already-approved registration (status='approved' covers both "registered" —
   upcoming — and "completed" — past, per mapCourse's display-only split), not just completed
   ones — the employee's already-committed spend, regardless of whether the course has happened
   yet. Deliberately broader than the Overview page's own budget ring, which only sums completed
   courses (index.html's TARGET_BUDGET section) — that's a display of money actually spent so
   far, whereas this is "how much of the annual budget is already spoken for" for the skip-HR
   decision. */
/* "Course Fee after Funding" — per employee: etraining_registration.fee_after_funding, HR-entered
   from the course's Registered Employees panel (PUT /api/courses/:trainingId/fee-after-funding).
   Callers pass a row whose fee_after_funding is the registration's (queries select
   r.fee_after_funding). When set, it replaces the course fee in every budget / actual-cost
   calculation; the bond threshold still uses the full course fee (fee_per_pax). */
/* Whether course feedback is mandatory, per explicit request. feedback_mandatory is HR's
   "Feedback is mandatory" tick on a Company course HR added: true = mandatory, false = not needed
   (even if External). NULL = any other course (someone's own course, Dept Admin Company course):
   mandatory if External, not needed if Internal. Optional = no reminder emails, and the course
   page offers it as optional. `training` is an etraining_training row (category = course type). */
function isFeedbackRequired(training) {
  if (!training) return false;
  if (training.feedback_mandatory === true || training.feedback_mandatory === false) return training.feedback_mandatory;
  return String(training.category || "").trim().toLowerCase() === "external";
}

function effectiveFee(training) {
  var f = training && training.fee_after_funding;
  if (f !== null && f !== undefined && f !== "") return parseFloat(f) || 0;
  return parseFloat(training && training.fee_per_pax) || 0;
}

// Calendar year (SGT) of a timestamp; defaults to now. Budget/hours are YTD — reset every Jan 1.
function sgtYear(d) {
  var t = d ? new Date(d).getTime() : Date.now();
  if (!Number.isFinite(t)) t = Date.now();
  return new Date(t + 8 * 3600 * 1000).getUTCFullYear();
}

// year: only courses starting in that SGT calendar year count (budget resets yearly); defaults to this year.
async function budgetUsedForEmployee(email, year) {
  var budgetRes = await pool.query(
    `SELECT COALESCE(SUM(COALESCE(r.fee_after_funding, t.fee_per_pax)), 0)::float AS used
     FROM etraining_registration r JOIN etraining_training t ON t.id = r.training_id
     WHERE lower(r.employee_email) = $1 AND r.status = 'approved'
       AND EXTRACT(YEAR FROM t.start_at AT TIME ZONE 'Asia/Singapore') = $2`,
    [String(email || "").toLowerCase(), year || sgtYear()]
  );
  return (budgetRes.rows[0] && budgetRes.rows[0].used) || 0;
}

/* Predicts, for a registration still sitting at the manager-approval stage, whether it'll end up
   skipping HR the same way the manager-approve handler decides it for real — so the course detail
   page can hide "HR to Approve"/"HR Approve On" pre-emptively instead of only after the fact.
   Mirrors that handler's rule exactly: no bond required (fee < BOND_FEE_THRESHOLD) and adding this
   course's fee keeps the employee under TARGET_BUDGET. Only meaningful while approvalStage is
   still "manager" — once a real decision has happened, the mapCourse-level check (finalized status
   with no hr_decision_at) is authoritative instead. */
// budgetFee: the fee counted against the budget (fee after funding, if set) — defaults to feePerPax.
// startAt: the course's start, so it's checked against that year's budget.
async function willSkipHrForPendingCourse(employeeEmail, feePerPax, budgetFee, startAt) {
  // fee_per_pax comes back from Postgres (a NUMERIC column) as a string via the pg driver, not a
  // JS number — parseFloat defensively here so a caller that forgets to do it first (as both
  // read-only prediction call sites did) gets correct arithmetic instead of silent string
  // concatenation (e.g. 1300 + "1000" -> "13001000", which then divides to a huge, always-"over
  // budget" number). The real approve-decision call site already parseFloat's before calling in,
  // so this is a no-op there.
  var fee = parseFloat(feePerPax) || 0;
  // Budget and bond amount are per occupation code (occupationLimitsForEmployee).
  var emp = await findEmployeeByEmail(employeeEmail).catch(function () { return null; });
  if (requiresBondFor(emp, fee)) return false;
  var budget = occupationLimitsForEmployee(emp, sgtYear(startAt)).budget;
  var budgetUsed = await budgetUsedForEmployee(employeeEmail, sgtYear(startAt));
  var countedFee = budgetFee === undefined ? fee : (parseFloat(budgetFee) || 0);
  // A free course stays under budget even for a code whose budget is 0 (e.g. INTERN).
  if (countedFee === 0) return budgetUsed <= budget;
  return budgetUsed + countedFee < budget;
}

/* Add Course "Course Format" choices — keep in sync with COURSE_FORMATS in index.html. Anything
   else (or missing) is stored as '' rather than trusted as free text. */
var COURSE_FORMATS = ["Online - Conference", "Online - Training Course/Workshop", "On-site - Conference", "On-site - Training Course/Workshop"];
// Add/Edit Course "Location" (free text, user 2026-12-01); '' = not set.
function locationOf(b) {
  return String((b && b.location) || "").trim().slice(0, 500);
}
function courseFormatOf(b) {
  return COURSE_FORMATS.indexOf(b.courseFormat) !== -1 ? b.courseFormat : "";
}

/* Course Type "External" (stored in etraining_training.category) — these get the extra
   "Awaiting HR Registration" stage before a registration is final (user 2026-12-01). */
function isExternalCourse(training) {
  return String((training && training.category) || "").trim().toLowerCase() === "external";
}

function mapCourse(training, reg, expectedManager, expectedHr) {
  var hasReg = !!reg;
  var status, approvalStage;
  /* DB status stays just pending/approved/rejected — 'registered' vs 'completed' below is a
     display-only split computed at read time (approved + course already ended = completed),
     never written back to etraining_registration. */
  if (!hasReg) {
    /* Callers that already filter to status='open' trainings (the /api/courses "open" query)
       always get "open" here, unchanged. /api/library passes every training regardless of its
       own status column, so a non-open one (e.g. an employee's self-initiated course) needs a
       distinct label — "internal" — so the UI doesn't offer a Register button for it. */
    status = training.status === "open" ? "open" : "internal";
  } else if (reg.status === "approved") {
    var isPast = training.end_at && new Date(training.end_at).getTime() < Date.now();
    status = isPast ? "completed" : "registered";
  } else {
    status = reg.status;
    if (status === "pending") approvalStage = reg.awaiting_registration ? "registration" : (reg.hod_decision_at ? "hr" : "manager");
  }
  return {
    id: hasReg ? reg.id : training.id,
    trainingId: training.id,
    title: training.title,
    status: status,
    approvalStage: approvalStage,
    date: toDateStr(training.start_at),
    dateTo: toDateStr(training.end_at),
    timeFrom: toTimeStr(training.start_at),
    timeTo: toTimeStr(training.end_at),
    hours: computeTrainingHours(training, reg),
    // null = same hours every day (timeFrom-timeTo); otherwise one {date, from, to} per day.
    dayTimes: parseDayTimes(training.day_times),
    provider: training.provider || "",
    description: training.description || "",
    initiatedBy: training.initiated_by || "Employee",
    courseType: training.category || "Internal",
    category: training.training_category || "",
    createdBy: training.created_by || "",
    // Empty for courses created before this column existed — client falls back to createdBy (name).
    createdByEmail: training.created_by_email || "",
    createdByDept: training.created_by_dept || "",
    /* Who REGISTERED for the course — distinct from createdBy (who created the course itself),
       and can legitimately be the same person (e.g. HR creating a course "for myself"). Only
       populated by call sites that resolve the registrant's directory name onto reg.employee_name
       (currently /api/approvals, for the "Requested By" column on Pending My Approval) — empty
       everywhere else since nothing else displays it. */
    requestedBy: hasReg ? (reg.employee_name || reg.employee_email || "") : "",
    /* When there's no registration (an open "Company" course, or /api/library's view of any
       training), fall back to the training's own created_at instead of leaving this blank —
       previously always undefined here, so open courses' "Created" row always showed "—". */
    createdAt: toIsoMinute(hasReg ? reg.created_at : training.created_at),
    // The course/training's own creation time — distinct from createdAt above (which is really
    // "registered on": the registration's created_at, falling back to the training's only when
    // there's no registration at all). Always the training's, regardless of hasReg.
    trainingCreatedAt: toIsoMinute(training.created_at),
    managerApprovedAt: hasReg ? toIsoMinute(reg.hod_decision_at) : undefined,
    managerApprover: hasReg ? (reg.hod_decision_by || expectedManager || "") : "",
    hrApprover: hasReg ? (reg.hr_decision_by || (reg.has_bond_signature ? SETTINGS.bondHr.name : expectedHr) || "") : "",
    hrApprovedAt: hasReg ? toIsoMinute(reg.hr_decision_at) : undefined,
    rejectionReason: hasReg ? (reg.rejection_reason || "") : "",
    withdrawRemark: hasReg ? (reg.withdraw_remark || "") : "",
    withdrawnAt: hasReg ? toIsoMinute(reg.withdrawn_at) : undefined,
    /* Whether a training-bond letter was signed for this registration (fee >= $1,200 personal
       course — see POST /api/courses), from the dedicated etraining_bond_letter table — just a
       flag + timestamp here, never the signed PDF itself (that's a separate, larger payload
       fetched on demand via GET /api/registrations/:id/bond-signature.pdf only when someone
       actually wants to view it). */
    hasBondSignature: hasReg ? !!reg.has_bond_signature : false,
    bondSignedAt: hasReg ? toIsoMinute(reg.bond_signed_at) : undefined,
    courseLink: training.course_link || "",
    brochureUrl: training.brochure_url || "",
    feePerPax: Number(training.fee_per_pax) || 0,
    // null when HR hasn't entered one; budgetFee is what budget/cost calculations should use.
    feeAfterFunding: (training.fee_after_funding === null || training.fee_after_funding === undefined) ? null : (Number(training.fee_after_funding) || 0),
    budgetFee: effectiveFee(training),
    momMandatory: !!training.mom_mandatory,
    // HR's "Feedback is mandatory" tick (Company courses); feedbackRequired = the effective rule.
    feedbackMandatory: !!training.feedback_mandatory,
    feedbackRequired: isFeedbackRequired(training),
    certValidityYears: training.cert_validity_years ? Number(training.cert_validity_years) : null,
    courseFormat: training.course_format || "",
    location: training.location || "",
    // External courses need HR to confirm the registration after approval (awaiting_registration).
    needsRegistration: isExternalCourse(training),
    registrationConfirmedBy: hasReg ? (reg.registration_confirmed_by || "") : "",
    registrationConfirmedAt: hasReg ? toIsoMinute(reg.registration_confirmed_at) : undefined,
  };
}

/* Every training's id/title/date, with no role restriction and no registration/status data —
   used purely so the client's duplicate-title "(session N)" numbering (courseDisplayTitle() in
   index.html) can be computed against the WHOLE catalog for every viewer, instead of each role's
   own narrower allTrainings() scope (which used to make the same course show a suffix for HR but
   not for the plain-user employee who registered for it, since they could only see their own
   single copy). Titles/dates aren't sensitive, so this is safe to expose to any signed-in user. */
app.get("/api/training-titles", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });
    var result = await pool.query("SELECT id, title, start_at FROM etraining_training");
    return res.json({
      ok: true,
      trainings: result.rows.map(function (r) { return { id: r.id, title: r.title, date: toDateStr(r.start_at) }; }),
    });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load training titles." });
  }
});

app.get("/api/courses", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var mineRes = await pool.query(
      `SELECT
         r.id AS reg_id, r.status AS reg_status, r.hod_decision_by, r.hod_decision_at,
         r.hr_decision_by, r.hr_decision_at, r.awaiting_registration, r.registration_confirmed_by, r.registration_confirmed_at, r.created_at AS reg_created_at, r.hours_override AS reg_hours_override, r.rejection_reason, r.withdraw_remark, r.withdrawn_at,
         bl.signed_at AS bond_signed_at, (bl.id IS NOT NULL) AS has_bond_signature,
         t.id AS training_id, t.title, t.description, t.category, t.training_category, t.start_at, t.end_at,
         t.created_by, t.created_by_email, t.created_by_dept, t.provider, t.course_link, t.brochure_url, t.fee_per_pax, r.fee_after_funding, t.mom_mandatory, t.feedback_mandatory, t.cert_validity_years, t.course_format, t.location, t.day_times, t.hours_override, t.initiated_by,
         t.created_at AS training_created_at
       FROM etraining_registration r
       JOIN etraining_training t ON t.id = r.training_id
       LEFT JOIN etraining_bond_letter bl ON bl.registration_id = r.id
       WHERE lower(r.employee_email) = lower($1)`,
      [user.email]
    );
    /* "Company" courses (status='open', added by HR for everyone) show up here instantly — no
       registration to gate on. Personal/"Myself" courses (status='internal', created by an
       employee for themselves) only surface to OTHER employees once the manager/HOD has approved
       (its auto-created registration is 'approved', or still 'pending' but already past the
       manager stage, i.e. only waiting on HR — per explicit request 2026-09-30). Not shown
       while still awaiting the manager, or if rejected.
       Still excludes trainings the viewer already has their own registration against (that copy
       comes back via `mine` above, with their real pending/approved/rejected status instead of
       this generic no-registration view). */
    var openRes = await pool.query(
      `SELECT t.* FROM etraining_training t
       WHERE (
         t.status = 'open'
         OR (t.status = 'internal' AND EXISTS (
           SELECT 1 FROM etraining_registration r2
           WHERE r2.training_id = t.id
             AND (r2.status = 'approved' OR (r2.status = 'pending' AND r2.hod_decision_at IS NOT NULL))
         ))
       )
       AND t.id NOT IN (
         SELECT training_id FROM etraining_registration WHERE lower(employee_email) = lower($1)
       )
       -- Past catalog courses aren't shown anywhere for a non-registrant (screens hide them), so
       -- don't ship them (~1,100 migrated AppSheet courses). HR still gets them via /api/library.
       AND (t.start_at AT TIME ZONE 'Asia/Singapore')::date >= (now() AT TIME ZONE 'Asia/Singapore')::date`,
      [user.email]
    );

    var requester = await findEmployeeByEmail(user.email).catch(function () { return null; });
    var expectedManager = (requester && requester.mgr) || "";
    var expectedHr = hrPicForDept(requester && requester.dept).name;

    var mine = await Promise.all(mineRes.rows.map(async function (row) {
      var reg = { id: row.reg_id, status: row.reg_status, hod_decision_by: row.hod_decision_by, hod_decision_at: row.hod_decision_at, hr_decision_by: row.hr_decision_by, hr_decision_at: row.hr_decision_at, awaiting_registration: row.awaiting_registration, registration_confirmed_by: row.registration_confirmed_by, registration_confirmed_at: row.registration_confirmed_at, created_at: row.reg_created_at, hours_override: row.reg_hours_override, rejection_reason: row.rejection_reason, withdraw_remark: row.withdraw_remark, withdrawn_at: row.withdrawn_at, has_bond_signature: row.has_bond_signature, bond_signed_at: row.bond_signed_at };
      var training = { id: row.training_id, title: row.title, description: row.description, category: row.category, training_category: row.training_category, start_at: row.start_at, end_at: row.end_at, created_by: row.created_by, created_by_email: row.created_by_email, created_by_dept: row.created_by_dept, provider: row.provider, course_link: row.course_link, brochure_url: row.brochure_url, location: row.location, fee_per_pax: row.fee_per_pax, fee_after_funding: row.fee_after_funding, mom_mandatory: row.mom_mandatory, feedback_mandatory: row.feedback_mandatory, cert_validity_years: row.cert_validity_years, course_format: row.course_format, day_times: row.day_times, initiated_by: row.initiated_by, created_at: row.training_created_at };
      var course = mapCourse(training, reg, expectedManager, expectedHr);
      // Predicted skip-HR outcome, only meaningful while still awaiting the manager's decision —
      // see willSkipHrForPendingCourse's comment.
      if (course.status === "pending" && course.approvalStage === "manager") {
        course.willSkipHr = await willSkipHrForPendingCourse(user.email, training.fee_per_pax || 0, effectiveFee(training), training.start_at);
      }
      return course;
    }));
    var open = openRes.rows.map(function (t) { return mapCourse(t, null, expectedManager, expectedHr); });

    return res.json({ ok: true, courses: mine.concat(open) });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load courses." });
  }
});

/* Course Library (HR only) — every course that has ever been created, regardless of status,
   not scoped to any one person's registrations. Visually a duplicate of the Available Courses
   grid on the client, just backed by the full etraining_training catalog instead of only
   status='open' rows. */
app.get("/api/library", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    // HR, and Dept Admin (user 2026-12-01).
    if (!requester || ["hr", "admin"].indexOf(roleForEmployee(requester)) === -1) {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }

    var trainingRes = await pool.query(`SELECT * FROM etraining_training ORDER BY start_at DESC`);
    /* Course Library "All reminders sent" filter: per course, how many approved attendees have had
       all 3 feedback reminders (survey-reminders cron cap) and still haven't submitted feedback. */
    var exhaustedRes = await pool.query(
      `SELECT r.training_id, COUNT(*)::int AS n
       FROM etraining_registration r
       LEFT JOIN etraining_survey s ON s.registration_id = r.id
       WHERE r.status = 'approved' AND r.survey_reminder_count >= 3 AND s.id IS NULL
       GROUP BY r.training_id`
    );
    var exhaustedBy = {};
    exhaustedRes.rows.forEach(function (row) { exhaustedBy[row.training_id] = row.n; });
    var courses = trainingRes.rows.map(function (t) {
      var c = mapCourse(t, null, "", SETTINGS.hrPicDefault.name);
      c.feedbackRemindersExhausted = exhaustedBy[t.id] || 0;
      return c;
    });

    return res.json({ ok: true, courses: courses });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load library." });
  }
});

/* Every registration against one training — HR-only. Backs the "who registered" table shown on
   course detail (below the description) for HR viewers, mainly useful for open/Company courses
   that multiple employees can register for independently. */
app.get("/api/courses/:trainingId/registrations", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    // HR, and Dept Admin (user 2026-12-01).
    if (!requester || ["hr", "admin"].indexOf(roleForEmployee(requester)) === -1) {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }

    var directoryRows = await getEmployeeDirectory();
    var nameByEmail = {};
    var deptByEmail = {};
    directoryRows.forEach(function (e) {
      nameByEmail[e.email] = e.name || e.email;
      deptByEmail[String(e.email || "").toLowerCase()] = e.dept || "";
    });

    var result = await pool.query(
      `SELECT r.id AS reg_id, r.employee_email, r.status, r.hod_decision_by, r.hod_decision_at, r.hr_decision_by, r.hr_decision_at, r.created_at,
              r.fee_after_funding, r.awaiting_registration, r.withdraw_remark, r.withdrawn_at,
              s.id AS survey_id, s.rating, s.recommend, s.liked_most, s.improvements, s.answers, s.form_snapshot, s.updated_at
       FROM etraining_registration r
       LEFT JOIN etraining_survey s ON s.registration_id = r.id
       WHERE r.training_id = $1 ORDER BY r.created_at ASC`,
      [req.params.trainingId]
    );
    var registrants = result.rows.map(function (r) {
      var email = String(r.employee_email || "").toLowerCase();
      return {
        email: r.employee_email,
        name: nameByEmail[email] || r.employee_email,
        dept: deptByEmail[email] || "",
        status: r.status,
        stage: r.status === "pending" ? (r.awaiting_registration ? "registration" : r.hod_decision_at ? "hr" : "manager") : null,
        withdrawRemark: r.withdraw_remark || "",
        registeredAt: toIsoMinute(r.created_at),
        registrationId: r.reg_id,
        survey: r.survey_id ? surveyResponseJson(r) : null,
        // null = HR hasn't entered one (budget/cost use the full course fee).
        feeAfterFunding: r.fee_after_funding === null || r.fee_after_funding === undefined ? null : Number(r.fee_after_funding),
      };
    });

    var formRes = await pool.query("SELECT feedback_form, feedback_objectives, feedback_followup FROM etraining_training WHERE id = $1", [req.params.trainingId]);
    var fr = formRes.rows[0] || {};
    return res.json({ ok: true, registrants: registrants, feedbackForm: feedbackFormForTraining(formRes.rows[0]),
      summaryNotes: { objectives: fr.feedback_objectives || "", followUp: fr.feedback_followup || "" } });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load registrants." });
  }
});

/* HR-only: save "Course Fee after Funding" for each registered employee of one course, from the
   Registered Employees panel's table. Body {fees:[{registrationId, feeAfterFunding}]};
   feeAfterFunding null/"" clears it (back to the full course fee). Only registrations of this
   course are touched. */
app.put("/api/courses/:trainingId/fee-after-funding", async function (req, res) {
  try {
    var user = await requireHrRequester(req, res);
    if (!user) return;
    var fees = Array.isArray(req.body && req.body.fees) ? req.body.fees : [];
    for (var i = 0; i < fees.length; i++) {
      var v = fees[i] && fees[i].feeAfterFunding;
      if (v === null || v === undefined || v === "") continue;
      var n = parseFloat(v);
      if (!Number.isFinite(n) || n < 0) return res.status(400).json({ ok: false, error: "Course fee after funding must be 0 or more." });
    }
    var updated = 0;
    for (var j = 0; j < fees.length; j++) {
      var f = fees[j] || {};
      var val = (f.feeAfterFunding === null || f.feeAfterFunding === undefined || f.feeAfterFunding === "")
        ? null : Math.round(parseFloat(f.feeAfterFunding) * 100) / 100;
      var r = await pool.query(
        "UPDATE etraining_registration SET fee_after_funding = $3 WHERE id = $1 AND training_id = $2",
        [f.registrationId, req.params.trainingId, val]
      );
      updated += r.rowCount;
    }
    return res.json({ ok: true, updated: updated });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to save course fee after funding." });
  }
});

/* This course's feedback form, for HR to edit from the course page. PUT {feedbackForm} saves a
   form for THIS course only (no other course changes); PUT {reset:true} goes back to the standard
   form. Responses already submitted keep their own snapshot either way. */
app.get("/api/courses/:trainingId/feedback-form", async function (req, res) {
  try {
    var user = await requireHrRequester(req, res);
    if (!user) return;
    var t = await pool.query("SELECT feedback_form FROM etraining_training WHERE id = $1", [req.params.trainingId]);
    if (!t.rows[0]) return res.status(404).json({ ok: false, error: "Course not found." });
    return res.json({ ok: true, form: feedbackFormForTraining(t.rows[0]), isCustom: !!t.rows[0].feedback_form, standardForm: FEEDBACK_FORM_DEFAULT });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load feedback form." });
  }
});
app.put("/api/courses/:trainingId/feedback-form", async function (req, res) {
  try {
    var user = await requireHrRequester(req, res);
    if (!user) return;
    var b = req.body || {};
    var form = null;
    if (!b.reset) {
      try { form = normalizeFeedbackForm(b.feedbackForm); }
      catch (err) { if (err.userFacing) return res.status(400).json({ ok: false, error: err.message }); throw err; }
    }
    var upd = await pool.query("UPDATE etraining_training SET feedback_form = $2::jsonb WHERE id = $1 RETURNING id",
      [req.params.trainingId, form ? JSON.stringify(form) : null]);
    if (!upd.rows[0]) return res.status(404).json({ ok: false, error: "Course not found." });
    console.log("Feedback form " + (form ? "updated" : "reset") + " for " + req.params.trainingId + " by " + user.email);
    return res.json({ ok: true, form: form || FEEDBACK_FORM_DEFAULT, isCustom: !!form });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to save feedback form." });
  }
});

/* HR-written Course Objectives / Follow-Up Actions shown in the Feedback Summary evaluation table. */
app.put("/api/courses/:trainingId/feedback-summary-notes", async function (req, res) {
  try {
    var user = await requireHrRequester(req, res);
    if (!user) return;
    var b = req.body || {};
    var objectives = String(b.objectives || "").slice(0, 4000);
    var followUp = String(b.followUp || "").slice(0, 4000);
    var upd = await pool.query("UPDATE etraining_training SET feedback_objectives = $2, feedback_followup = $3 WHERE id = $1 RETURNING id",
      [req.params.trainingId, objectives, followUp]);
    if (!upd.rows[0]) return res.status(404).json({ ok: false, error: "Course not found." });
    return res.json({ ok: true, objectives: objectives, followUp: followUp });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to save." });
  }
});

/* Feedback files for one course (HR only): Excel or PDF, max 10 MB each, any number per course.
   Upload sends the raw file as the body (Content-Type below) with its name in X-File-Name, the
   same way as certificates. */
const FEEDBACK_FILE_MIME_TYPES = [
  "application/pdf",
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  "application/vnd.ms-excel",
];
function feedbackFileJson(row) {
  return { id: row.id, fileName: row.file_name, mimeType: row.mime_type, uploadedBy: row.uploaded_by, uploadedAt: toIsoMinute(row.uploaded_at) };
}
app.get("/api/courses/:trainingId/feedback-files", async function (req, res) {
  try {
    var user = await requireHrRequester(req, res);
    if (!user) return;
    var r = await pool.query(
      "SELECT id, file_name, mime_type, uploaded_by, uploaded_at FROM etraining_feedback_file WHERE training_id = $1 ORDER BY uploaded_at ASC",
      [req.params.trainingId]
    );
    return res.json({ ok: true, files: r.rows.map(feedbackFileJson) });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load feedback files." });
  }
});
app.post(
  "/api/courses/:trainingId/feedback-files",
  express.raw({ type: FEEDBACK_FILE_MIME_TYPES, limit: "10mb" }),
  async function (req, res) {
    try {
      var user = await requireHrRequester(req, res);
      if (!user) return;
      var t = await pool.query("SELECT id FROM etraining_training WHERE id = $1", [req.params.trainingId]);
      if (!t.rows[0]) return res.status(404).json({ ok: false, error: "Course not found." });
      var mime = String(req.headers["content-type"] || "").split(";")[0].trim().toLowerCase();
      if (FEEDBACK_FILE_MIME_TYPES.indexOf(mime) === -1 || !Buffer.isBuffer(req.body) || !req.body.length) {
        return res.status(400).json({ ok: false, error: "Please upload an Excel or PDF file." });
      }
      var fileName = "feedback" + (mime === "application/pdf" ? ".pdf" : mime === "application/vnd.ms-excel" ? ".xls" : ".xlsx");
      try { fileName = decodeURIComponent(String(req.headers["x-file-name"] || "")).replace(/[\r\n"]/g, "").slice(0, 200) || fileName; } catch (e) { /* keep default */ }
      var id = "fbfile-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 8);
      var ins = await pool.query(
        `INSERT INTO etraining_feedback_file (id, training_id, file_name, mime_type, data, uploaded_by, uploaded_at)
         VALUES ($1, $2, $3, $4, $5, $6, now())
         RETURNING id, file_name, mime_type, uploaded_by, uploaded_at`,
        [id, req.params.trainingId, fileName, mime, req.body, user.email]
      );
      console.log("Feedback file " + id + " uploaded for " + req.params.trainingId + " by " + user.email);
      return res.json({ ok: true, file: feedbackFileJson(ins.rows[0]) });
    } catch (err) {
      console.error(err);
      return res.status(500).json({ ok: false, error: "Failed to upload feedback file." });
    }
  }
);
app.get("/api/courses/:trainingId/feedback-files/:fileId", async function (req, res) {
  try {
    var user = await requireHrRequester(req, res);
    if (!user) return;
    var r = await pool.query(
      "SELECT file_name, mime_type, data FROM etraining_feedback_file WHERE id = $1 AND training_id = $2",
      [req.params.fileId, req.params.trainingId]
    );
    var row = r.rows[0];
    if (!row) return res.status(404).json({ ok: false, error: "File not found." });
    res.setHeader("Content-Type", row.mime_type);
    res.setHeader("Content-Disposition", (row.mime_type === "application/pdf" ? "inline" : "attachment") +
      '; filename="' + String(row.file_name).replace(/[^\x20-\x7E]/g, "_") + '"');
    return res.send(row.data);
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load feedback file." });
  }
});
app.delete("/api/courses/:trainingId/feedback-files/:fileId", async function (req, res) {
  try {
    var user = await requireHrRequester(req, res);
    if (!user) return;
    var del = await pool.query("DELETE FROM etraining_feedback_file WHERE id = $1 AND training_id = $2 RETURNING id",
      [req.params.fileId, req.params.trainingId]);
    if (!del.rows[0]) return res.status(404).json({ ok: false, error: "File not found." });
    console.log("Feedback file " + req.params.fileId + " deleted from " + req.params.trainingId + " by " + user.email);
    return res.json({ ok: true });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to delete feedback file." });
  }
});

/* One survey row → client shape. `answers`/`form` are set for responses to the HR-editable form;
   `legacy` holds a response made with the original rating/recommend form (answers is null). */
function surveyResponseJson(row) {
  return {
    answers: row.answers || null,
    form: row.form_snapshot || null,
    legacy: row.answers ? null : {
      rating: row.rating, recommend: row.recommend, likedMost: row.liked_most, improvements: row.improvements,
    },
    submittedAt: toIsoMinute(row.updated_at),
  };
}

/* Submits (or updates, on resubmit) the feedback survey for one completed registration — only
   the registrant themselves can submit, and only once the course has actually completed
   (status='approved' and the training's end_at is in the past). */
app.post("/api/registrations/:id/survey", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var regRes = await pool.query("SELECT * FROM etraining_registration WHERE id = $1", [req.params.id]);
    var reg = regRes.rows[0];
    if (!reg) return res.status(404).json({ ok: false, error: "Registration not found." });
    if (String(reg.employee_email || "").toLowerCase() !== user.email.toLowerCase()) {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }
    if (reg.status !== "approved") {
      return res.status(400).json({ ok: false, error: "Only approved, completed courses can be surveyed." });
    }

    var trainingRes = await pool.query("SELECT end_at, feedback_form FROM etraining_training WHERE id = $1", [reg.training_id]);
    var training = trainingRes.rows[0];
    if (!training || new Date(training.end_at).getTime() > Date.now()) {
      return res.status(400).json({ ok: false, error: "This course hasn't completed yet." });
    }

    /* Answers are checked against this course's CURRENT form and stored with a snapshot of it, so
       the response still shows correctly after HR edits the form later. The old rating/recommend/
       liked_most/improvements columns are cleared — they only hold responses made with the
       original 4-question form. */
    var form = feedbackFormForTraining(training);
    var answers;
    try {
      answers = normalizeSurveyAnswers(form, (req.body || {}).answers);
    } catch (err) {
      if (err.userFacing) return res.status(400).json({ ok: false, error: err.message });
      throw err;
    }

    await pool.query(
      `INSERT INTO etraining_survey (id, registration_id, training_id, employee_email, answers, form_snapshot, created_at, updated_at)
       VALUES ($1, $2, $3, $4, $5::jsonb, $6::jsonb, now(), now())
       ON CONFLICT (registration_id) DO UPDATE SET
         answers = EXCLUDED.answers, form_snapshot = EXCLUDED.form_snapshot,
         rating = NULL, recommend = NULL, liked_most = NULL, improvements = NULL, updated_at = now()`,
      ["survey-" + reg.id, reg.id, reg.training_id, reg.employee_email, JSON.stringify(answers), JSON.stringify(form)]
    );

    return res.json({ ok: true });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to submit survey." });
  }
});

/* Completion certificate (JPG or PDF) for one completed registration. Upload: the registrant only,
   once the course is completed (same rule as the survey); the raw file is the request body
   (Content-Type image/jpeg or application/pdf, max 10 MB) and its name comes in X-File-Name.
   Re-uploading replaces the previous file. View/info: the registrant or HR. */
const CERT_MIME_TYPES = ["image/jpeg", "application/pdf"];
async function certificateAccess(req, res, ownerOnly) {
  var user = await getRequestUser(req);
  if (!user) { res.status(400).json({ ok: false, error: "Missing X-User-Email header" }); return null; }
  var regRes = await pool.query(
    "SELECT r.*, t.end_at FROM etraining_registration r JOIN etraining_training t ON t.id = r.training_id WHERE r.id = $1",
    [req.params.id]
  );
  var reg = regRes.rows[0];
  if (!reg) { res.status(404).json({ ok: false, error: "Registration not found." }); return null; }
  var isOwner = String(reg.employee_email || "").toLowerCase() === user.email.toLowerCase();
  if (!isOwner) {
    var requester = ownerOnly ? null : await findEmployeeByEmail(user.email);
    var allowed = !!requester && roleForEmployee(requester) === "hr";
    // User 2026-12-01: Report viewers (HOD / Dept Admin) for employees in their Report scope.
    if (!allowed && requester && canViewReport(requester)) {
      var regEmail = String(reg.employee_email || "").toLowerCase();
      allowed = reportScopeRows(await getEmployeeDirectory(), requester).some(function (e) {
        return String(e.email || "").toLowerCase() === regEmail;
      });
    }
    if (!allowed) {
      res.status(403).json({ ok: false, error: "Not authorized." });
      return null;
    }
  }
  return reg;
}

app.post(
  "/api/registrations/:id/certificate",
  express.raw({ type: CERT_MIME_TYPES, limit: "10mb" }),
  async function (req, res) {
    try {
      var reg = await certificateAccess(req, res, true);
      if (!reg) return;
      if (reg.status !== "approved" || !reg.end_at || new Date(reg.end_at).getTime() > Date.now()) {
        return res.status(400).json({ ok: false, error: "You can upload a certificate once the course is completed." });
      }
      var mime = String(req.headers["content-type"] || "").split(";")[0].trim().toLowerCase();
      if (CERT_MIME_TYPES.indexOf(mime) === -1 || !Buffer.isBuffer(req.body) || !req.body.length) {
        return res.status(400).json({ ok: false, error: "Please upload a JPG or PDF file." });
      }
      var fileName = "certificate" + (mime === "application/pdf" ? ".pdf" : ".jpg");
      try { fileName = decodeURIComponent(String(req.headers["x-file-name"] || "")).replace(/[\r\n"]/g, "").slice(0, 200) || fileName; } catch (e) { /* keep default */ }

      await pool.query(
        `INSERT INTO etraining_certificate (registration_id, training_id, employee_email, file_name, mime_type, data, uploaded_at)
         VALUES ($1, $2, $3, $4, $5, $6, now())
         ON CONFLICT (registration_id) DO UPDATE SET
           file_name = EXCLUDED.file_name, mime_type = EXCLUDED.mime_type, data = EXCLUDED.data, uploaded_at = now()`,
        [reg.id, reg.training_id, reg.employee_email, fileName, mime, req.body]
      );
      return res.json({ ok: true });
    } catch (err) {
      console.error(err);
      return res.status(500).json({ ok: false, error: "Failed to upload certificate." });
    }
  }
);

// File details only (no data) — null when nothing has been uploaded yet.
app.get("/api/registrations/:id/certificate", async function (req, res) {
  try {
    var reg = await certificateAccess(req, res, false);
    if (!reg) return;
    var r = await pool.query("SELECT file_name, mime_type, uploaded_at FROM etraining_certificate WHERE registration_id = $1", [reg.id]);
    var row = r.rows[0];
    return res.json({ ok: true, certificate: row ? { fileName: row.file_name, mimeType: row.mime_type, uploadedAt: row.uploaded_at } : null });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load certificate." });
  }
});

app.get("/api/registrations/:id/certificate/file", async function (req, res) {
  try {
    var reg = await certificateAccess(req, res, false);
    if (!reg) return;
    var r = await pool.query("SELECT file_name, mime_type, data FROM etraining_certificate WHERE registration_id = $1", [reg.id]);
    var row = r.rows[0];
    if (!row) return res.status(404).json({ ok: false, error: "No certificate uploaded." });
    res.setHeader("Content-Type", row.mime_type);
    res.setHeader("Content-Disposition", 'inline; filename="' + String(row.file_name).replace(/[^\x20-\x7E]/g, "_") + '"');
    return res.send(row.data);
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load certificate." });
  }
});

/* Fetches the survey response for one registration — the registrant themselves (to show their
   own submitted answers / prefill the edit form), or HR (to review responses via the Registered
   Employees table). Returns survey: null if nothing's been submitted yet, not a 404, since "no
   response yet" is an expected, normal state here. */
app.get("/api/registrations/:id/survey", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var regRes = await pool.query("SELECT * FROM etraining_registration WHERE id = $1", [req.params.id]);
    var reg = regRes.rows[0];
    if (!reg) return res.status(404).json({ ok: false, error: "Registration not found." });

    var isOwner = String(reg.employee_email || "").toLowerCase() === user.email.toLowerCase();
    if (!isOwner) {
      var requester = await findEmployeeByEmail(user.email);
      if (!requester || roleForEmployee(requester) !== "hr") {
        return res.status(403).json({ ok: false, error: "Not authorized." });
      }
    }

    var result = await pool.query(
      "SELECT rating, recommend, liked_most, improvements, answers, form_snapshot, updated_at FROM etraining_survey WHERE registration_id = $1",
      [req.params.id]
    );
    var row = result.rows[0];
    // courseForm = the form to fill in / edit now (the course's current form).
    var formRes = await pool.query("SELECT feedback_form, feedback_mandatory, category FROM etraining_training WHERE id = $1", [reg.training_id]);
    // HR has uploaded feedback files for this course — employees don't need to submit (and aren't reminded).
    var filesRes = await pool.query("SELECT 1 FROM etraining_feedback_file WHERE training_id = $1 LIMIT 1", [reg.training_id]);
    return res.json({ ok: true, survey: row ? surveyResponseJson(row) : null, courseForm: feedbackFormForTraining(formRes.rows[0]), feedbackFilesUploaded: filesRes.rows.length > 0, feedbackRequired: isFeedbackRequired(formRes.rows[0]) });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load survey." });
  }
});

/* Survey-reminder sweep — triggered by the Cloud Scheduler job "plg-etraining-survey-reminders"
   (runs daily, 9am SGT). Per explicit request: first reminder the day after the course ends, then
   every 2 days, at most 3 reminders — all by SGT calendar date, so a course ending 2 Nov (any time)
   is reminded 3, 5 and 7 Nov. Only approved registrations on a course where feedback is mandatory (isFeedbackRequired) with
   no survey response yet; each send
   stamps survey_reminder_sent_at, a 2-day survey_deadline_at (the email's "Deadline" row) and bumps
   survey_reminder_count. */
app.post("/api/cron/survey-reminders", async function (req, res) {
  try {
    if (!(await isAuthorizedCronRequest(req))) {
      return res.status(403).json({ ok: false, error: "Forbidden" });
    }

    var due = await pool.query(
      `SELECT r.id, r.employee_email, t.title, t.start_at, t.end_at
       FROM etraining_registration r
       JOIN etraining_training t ON t.id = r.training_id
       LEFT JOIN etraining_survey s ON s.registration_id = r.id
       WHERE r.status = 'approved'
         AND (t.end_at AT TIME ZONE 'Asia/Singapore')::date < (now() AT TIME ZONE 'Asia/Singapore')::date
         AND s.id IS NULL
         AND NOT EXISTS (SELECT 1 FROM etraining_feedback_file f WHERE f.training_id = r.training_id)
         AND r.training_id NOT LIKE 'mig-%' -- migrated from the old AppSheet system: no feedback asked
         -- feedback mandatory only (same rule as isFeedbackRequired): HR's tick if set, else External
         AND COALESCE(t.feedback_mandatory, lower(trim(COALESCE(t.category, ''))) = 'external')
         AND r.survey_reminder_count < 3
         AND (r.survey_reminder_sent_at IS NULL
              OR (r.survey_reminder_sent_at AT TIME ZONE 'Asia/Singapore')::date + 2 <= (now() AT TIME ZONE 'Asia/Singapore')::date)`
    );

    var sent = 0;
    for (var i = 0; i < due.rows.length; i++) {
      var reg = due.rows[i];
      try {
        var deadline = new Date(Date.now() + 2 * 24 * 60 * 60 * 1000);
        await sendSurveyReminderEmail({ title: reg.title, start_at: reg.start_at, end_at: reg.end_at }, reg, deadline);
        await pool.query("UPDATE etraining_registration SET survey_reminder_sent_at = now(), survey_deadline_at = $2, survey_reminder_count = survey_reminder_count + 1 WHERE id = $1", [reg.id, deadline]);
        sent++;
      } catch (err) {
        console.error("Survey reminder failed for registration " + reg.id + ":", err);
      }
    }

    // Course-day reminders ride on the same daily 09:00 job; a failure here mustn't hide the survey results.
    var courseDay = null;
    try {
      courseDay = await sendCourseDayReminders();
    } catch (err) {
      console.error("Course-day reminders failed:", err);
    }

    return res.json({ ok: true, checked: due.rows.length, sent: sent, courseDayReminders: courseDay });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to send survey reminders." });
  }
});

/* Daily MOM-certificate expiry sweep — Cloud Scheduler job "plg-etraining-mom-cert-reminders".
   For every approved registration on a MOM mandatory course that has ended, the certificate
   expires cert_validity_years after the course end date (SGT). HR is emailed once when the expiry
   is within 2 months ('2m') and once more within 1 month ('1m') — e.g. course ends 15/10/2026,
   valid 1 year → expires 15/10/2027 → reminders on 15/08/2027 and 15/09/2027. If a run is
   missed the reminder still goes out on the next run inside its window; a '2m' reminder that's
   already inside the 1-month window is skipped in favour of '1m'. One email per (HR PIC, course,
   stage), listing every employee due; the recipient is the HR PIC for each employee's department. */
app.post("/api/cron/mom-cert-reminders", async function (req, res) {
  try {
    if (!(await isAuthorizedCronRequest(req))) {
      return res.status(403).json({ ok: false, error: "Forbidden" });
    }

    var due = await pool.query(
      `WITH x AS (
         SELECT r.id AS reg_id, r.employee_email, t.id AS training_id, t.title, t.provider, t.start_at, t.end_at,
                t.cert_validity_years,
                ((t.end_at AT TIME ZONE 'Asia/Singapore')::date + make_interval(years => t.cert_validity_years))::date AS expiry,
                (now() AT TIME ZONE 'Asia/Singapore')::date AS today
         FROM etraining_registration r
         JOIN etraining_training t ON t.id = r.training_id
         WHERE r.status = 'approved' AND t.mom_mandatory = true AND t.cert_validity_years >= 1 AND t.end_at < now()
       ), staged AS (
         SELECT x.*,
           CASE
             WHEN today >= expiry - interval '1 month' AND today < expiry THEN '1m'
             WHEN today >= expiry - interval '2 months' AND today < expiry - interval '1 month' THEN '2m'
           END AS stage
         FROM x
       )
       SELECT s.*, to_char(s.expiry, 'YYYY-MM-DD') AS expiry_str
       FROM staged s
       WHERE s.stage IS NOT NULL
         AND NOT EXISTS (SELECT 1 FROM etraining_mom_reminder m WHERE m.registration_id = s.reg_id AND m.stage = s.stage)`
    );

    var directory = await getEmployeeDirectory();
    var byEmail = {};
    directory.forEach(function (e) { byEmail[String(e.email).toLowerCase()] = e; });

    // Group by HR PIC + course + stage.
    var groups = {};
    due.rows.forEach(function (row) {
      var emp = byEmail[String(row.employee_email).toLowerCase()] || { email: row.employee_email, name: row.employee_email, dept: "" };
      var hrEmail = hrPicForDept(emp.dept).email;
      var key = hrEmail + "|" + row.training_id + "|" + row.stage;
      if (!groups[key]) groups[key] = { hrEmail: hrEmail, row: row, stage: row.stage, items: [] };
      groups[key].items.push({ regId: row.reg_id, employee: emp });
    });

    var sent = 0;
    var keys = Object.keys(groups);
    for (var i = 0; i < keys.length; i++) {
      var g = groups[keys[i]];
      try {
        await sendMomCertReminderEmail(g.hrEmail, g.row, g.stage, g.items.map(function (it) { return it.employee; }));
        for (var j = 0; j < g.items.length; j++) {
          await pool.query(
            "INSERT INTO etraining_mom_reminder (registration_id, stage) VALUES ($1, $2) ON CONFLICT DO NOTHING",
            [g.items[j].regId, g.stage]
          );
        }
        sent++;
      } catch (err) {
        console.error("MOM certificate reminder failed for " + keys[i] + ":", err);
      }
    }

    // Separate sweep on the same daily job; a failure here mustn't hide the expiry results above.
    var upload = { due: 0, sent: 0 };
    try {
      upload = await sendCertUploadReminders();
    } catch (err) {
      console.error("Certificate upload reminders failed:", err);
    }

    return res.json({ ok: true, due: due.rows.length, emailsSent: sent, uploadRemindersDue: upload.due, uploadRemindersSent: upload.sent });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to send MOM certificate reminders." });
  }
});

/* Certificate-upload nudge, run from the daily MOM sweep above. Every approved registration on a
   MOM mandatory course that ended at least 1 month ago with no certificate on file gets an email
   to the employee, then another each week (cert_upload_reminder_sent_at) until one is uploaded.
   The window is 6.5 days rather than 7 so the daily 09:00 run's few seconds of jitter can't push
   a reminder to day 8. */
async function sendCertUploadReminders() {
  var due = await pool.query(
    `SELECT r.id, r.employee_email, t.title, t.provider, t.end_at
     FROM etraining_registration r
     JOIN etraining_training t ON t.id = r.training_id
     LEFT JOIN etraining_certificate c ON c.registration_id = r.id
     WHERE r.status = 'approved'
       AND t.mom_mandatory = true
       AND t.end_at <= now() - interval '1 month'
       AND c.registration_id IS NULL
       AND (r.cert_upload_reminder_sent_at IS NULL OR r.cert_upload_reminder_sent_at <= now() - interval '6 days 12 hours')`
  );

  var sent = 0;
  for (var i = 0; i < due.rows.length; i++) {
    var reg = due.rows[i];
    try {
      await sendCertUploadReminderEmail(reg);
      await pool.query("UPDATE etraining_registration SET cert_upload_reminder_sent_at = now() WHERE id = $1", [reg.id]);
      sent++;
    } catch (err) {
      console.error("Certificate upload reminder failed for registration " + reg.id + ":", err);
    }
  }
  return { due: due.rows.length, sent: sent };
}

/* Daily manager-recap sweep — triggered by the Cloud Scheduler job
   "plg-etraining-manager-daily-recap". Finds every registration still sitting at the manager
   stage (status='pending', hod_decision_at not yet set — same "stage" definition the decision
   route uses) whose submitter opted into notify_mode='daily_recap' instead of an immediate email
   (see the Add Course modal's checkbox and POST /api/courses). Groups them by (manager, course)
   pair and sends ONE recap email per course a manager has pending requests for — so a manager
   with several employees registered to the SAME course gets one email listing all of them,
   distinct from a separate email for a different course, rather than one giant email mixing every
   course together. Recomputed fresh every run (no "already sent" tracking): still-pending items
   keep appearing in tomorrow's recap too, same as a reminder, until the manager actually acts —
   or until the course's start date (SGT) has passed; the course day itself is the last recap. */
app.post("/api/cron/manager-daily-recap", async function (req, res) {
  try {
    if (!(await isAuthorizedCronRequest(req))) {
      return res.status(403).json({ ok: false, error: "Forbidden" });
    }

    var due = await pool.query(
      `SELECT r.employee_email, r.created_at, t.id AS training_id, t.title, t.description, t.provider, t.start_at, t.end_at,
              t.fee_per_pax, t.day_times
       FROM etraining_registration r
       JOIN etraining_training t ON t.id = r.training_id
       WHERE r.status = 'pending' AND r.hod_decision_at IS NULL AND r.notify_mode = 'daily_recap'
         AND (t.start_at AT TIME ZONE 'Asia/Singapore')::date >= (now() AT TIME ZONE 'Asia/Singapore')::date
       ORDER BY r.created_at ASC`
    );

    var byGroup = {};
    for (var i = 0; i < due.rows.length; i++) {
      var row = due.rows[i];
      var employee = await findEmployeeByEmail(row.employee_email).catch(function () { return null; });
      if (!employee || !employee.mgrEmail) continue;
      // Always group by the real manager so each recap lists only that manager's reports;
      // TEST_EMAIL_OVERRIDE is applied to the recipient alone, inside emailRecipient().
      var mgrKey = employee.mgrEmail;
      var groupKey = mgrKey + "||" + row.training_id;
      if (!byGroup[groupKey]) {
        byGroup[groupKey] = {
          mgrEmail: mgrKey,
          training: { id: row.training_id, title: row.title, description: row.description, provider: row.provider, start_at: row.start_at, end_at: row.end_at, fee_per_pax: row.fee_per_pax, day_times: row.day_times },
          registrants: [],
        };
      }
      byGroup[groupKey].registrants.push({ employee: employee, registeredAt: row.created_at });
    }

    var groups = Object.values(byGroup);
    var sent = 0;
    for (var j = 0; j < groups.length; j++) {
      try {
        await sendManagerDailyRecapEmail(groups[j].mgrEmail, groups[j].training, groups[j].registrants);
        sent++;
      } catch (err) {
        console.error("Manager daily recap failed for " + groups[j].mgrEmail + ":", err);
      }
    }

    // Reminders for 'immediate' registrations — own try/catch so a failure here never hides
    // the recap result above.
    var reminders = { due: 0, sent: 0 };
    try {
      reminders = await sendManagerApprovalReminders();
    } catch (err) {
      console.error("Manager approval reminders failed:", err);
    }

    return res.json({ ok: true, pendingItems: due.rows.length, recapsSent: sent, approvalRemindersDue: reminders.due, approvalRemindersSent: reminders.sent });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to send manager daily recaps." });
  }
});

/* Repeat reminders to the manager/HOD for 'immediate' registrations still at the manager stage
   ('daily_recap' ones already get the recap above every day). Cadence depends on how far off the
   course is: start date under 1 month away → every 2 days, otherwise weekly. Counted from the last
   reminder, or from submission (whose immediate email counts as the first notice). Stops once the
   manager decides, or after the course's start date (SGT). Intervals are 12h short of a full
   2 days / 7 days so the daily 09:00 run doesn't slip a day on timing jitter. */
async function sendManagerApprovalReminders() {
  var due = await pool.query(
    `SELECT r.id, r.employee_email, r.created_at, t.title, t.description, t.provider, t.start_at, t.end_at, t.fee_per_pax, t.day_times
     FROM etraining_registration r
     JOIN etraining_training t ON t.id = r.training_id
     WHERE r.status = 'pending' AND r.hod_decision_at IS NULL AND r.notify_mode <> 'daily_recap'
       AND (t.start_at AT TIME ZONE 'Asia/Singapore')::date >= (now() AT TIME ZONE 'Asia/Singapore')::date
       AND COALESCE(r.hod_reminder_sent_at, r.created_at) <= now() -
           CASE WHEN t.start_at < now() + interval '1 month' THEN interval '1 day 12 hours'
                ELSE interval '6 days 12 hours' END
     ORDER BY r.created_at ASC`
  );

  var sent = 0;
  for (var i = 0; i < due.rows.length; i++) {
    var row = due.rows[i];
    try {
      var employee = await findEmployeeByEmail(row.employee_email).catch(function () { return null; });
      if (!employee || !employee.mgrEmail) continue;
      await sendManagerApprovalReminderEmail(
        { title: row.title, description: row.description, provider: row.provider, start_at: row.start_at, end_at: row.end_at, fee_per_pax: row.fee_per_pax, day_times: row.day_times },
        employee, row.created_at);
      await pool.query("UPDATE etraining_registration SET hod_reminder_sent_at = now() WHERE id = $1", [row.id]);
      sent++;
    } catch (err) {
      console.error("Manager approval reminder failed for registration " + row.id + ":", err);
    }
  }
  return { due: due.rows.length, sent: sent };
}

/* The actual signed bond letter PDF, served directly (real Content-Type/Content-Disposition:
   inline response, same as GET /api/bond-template.pdf) rather than as a JSON-wrapped data URL —
   a plain <a href> to this endpoint lets Chrome render it immediately in a new tab, unlike a raw
   data: URL opened via window.open()/an async-built anchor, which was unreliable (blank until a
   manual refresh). Since a plain link can't send an X-User-Email header, identity comes from an
   `email` query param instead — same trust level as the header every other route already relies
   on unverified, not a new gap. Accessible to the registrant themselves, or any HOD/HR (an
   approver reviewing the request, or HR auditing it later). */
app.get("/api/registrations/:id/bond-signature.pdf", async function (req, res) {
  try {
    var email = String(req.query.email || "").toLowerCase();
    if (!email) return res.status(400).send("Missing email.");

    var regRes = await pool.query("SELECT employee_email FROM etraining_registration WHERE id = $1", [req.params.id]);
    var reg = regRes.rows[0];
    if (!reg) return res.status(404).send("Registration not found.");

    var isOwner = String(reg.employee_email || "").toLowerCase() === email;
    if (!isOwner) {
      var requester = await findEmployeeByEmail(email);
      var role = requester && roleForEmployee(requester);
      if (role !== "hr" && role !== "hod") {
        return res.status(403).send("Not authorized.");
      }
    }

    var bondRes = await pool.query("SELECT signature_pdf FROM etraining_bond_letter WHERE registration_id = $1", [req.params.id]);
    var bondLetter = bondRes.rows[0];
    if (!bondLetter) return res.status(404).send("No bond signature on file.");
    var base64 = String(bondLetter.signature_pdf).split(",")[1] || "";
    res.setHeader("Content-Type", "application/pdf");
    res.setHeader("Content-Disposition", 'inline; filename="signed-bond-letter.pdf"');
    return res.send(Buffer.from(base64, "base64"));
  } catch (err) {
    console.error(err);
    return res.status(500).send("Failed to load bond signature.");
  }
});

/* Pending requests where the viewer is the actual approver — as opposed to /api/courses,
   which only ever returns the viewer's OWN registrations. A HOD's queue is their full
   downline's registrations still awaiting the manager stage; HR's queue is every employee's
   registration already past the manager stage and awaiting HR sign-off (company-wide, since
   HR isn't scoped to one manager's reports). Self-registrations are excluded so a HOD/HR
   reviewing their own request doesn't see it duplicated between "My Courses" and this list. */
app.get("/api/approvals", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    if (!requester) return res.status(403).json({ ok: false, error: "Not authorized." });

    var role = roleForEmployee(requester);
    if (!canApproveEmployee(requester)) return res.status(403).json({ ok: false, error: "Not authorized." });

    var directoryRows = await getEmployeeDirectory();
    var mgrByEmail = {};
    var nameByEmail = {};
    var deptByEmail = {};
    directoryRows.forEach(function (e) {
      deptByEmail[e.email] = e.dept || "";
      mgrByEmail[e.email] = e.mgr || "";
      nameByEmail[e.email] = e.name || e.email;
    });

    // HR-stage rows (role "hr" only) and manager-stage rows (anyone with a downline — including
    // an HR user who is also someone's manager, e.g. Lee Hwee Min → Angel Cheah) are merged into
    // one queue. They can never overlap: HR-stage requires hod_decision_at IS NOT NULL, manager-
    // stage requires it IS NULL.
    var hrRows = [];
    var mgrRows = [];
    if (role === "hr") {
      // The HR-pending queue is scoped to the designated HR PICs (hrApproverEmails) — not shared
      // across every role="hr" employee. Any other HR-labeled account sees no HR-stage rows
      // (but still sees their own team's manager-stage rows below).
      var hrUserEmail = user.email.toLowerCase();
      if (hrApproverEmails().indexOf(hrUserEmail) !== -1) {
        var hrRes = await pool.query(
          `SELECT r.id AS reg_id, r.status AS reg_status, r.employee_email, r.hod_decision_by, r.hod_decision_at,
                  r.hr_decision_by, r.hr_decision_at, r.awaiting_registration, r.registration_confirmed_by, r.registration_confirmed_at, r.created_at AS reg_created_at, r.hours_override AS reg_hours_override, r.withdraw_remark, r.withdrawn_at,
                  bl.signed_at AS bond_signed_at, (bl.id IS NOT NULL) AS has_bond_signature,
                  t.id AS training_id, t.title, t.description, t.category, t.training_category, t.start_at, t.end_at,
                  t.created_by, t.created_by_email, t.created_by_dept, t.provider, t.course_link, t.brochure_url, t.fee_per_pax, r.fee_after_funding, t.mom_mandatory, t.feedback_mandatory, t.cert_validity_years, t.course_format, t.location, t.day_times, t.hours_override, t.initiated_by,
                  t.created_at AS training_created_at
           FROM etraining_registration r JOIN etraining_training t ON t.id = r.training_id
           LEFT JOIN etraining_bond_letter bl ON bl.registration_id = r.id
           WHERE r.status = 'pending' AND r.hod_decision_at IS NOT NULL AND lower(r.employee_email) != lower($1)`,
          [user.email]
        );
        // Only the registrations this HR user is the designated PIC for (bonded -> Annie Ong,
        // otherwise by the employee's department — see hrPicForDept).
        hrRows = hrRes.rows.filter(function (row) {
          var pic = row.has_bond_signature && !row.awaiting_registration ? SETTINGS.bondHr.email : hrPicForDept(deptByEmail[String(row.employee_email || "").toLowerCase()]).email;
          return String(pic || "").toLowerCase() === hrUserEmail;
        });
      }
    }
    // Manager-stage requests go to the registrant's direct manager only — not skip-level managers.
    var downlineEmails = directReportsOf(directoryRows, user.email).map(function (e) { return String(e.email || "").toLowerCase(); });
    if (downlineEmails.length > 0) {
      var mgrRes = await pool.query(
        `SELECT r.id AS reg_id, r.status AS reg_status, r.employee_email, r.hod_decision_by, r.hod_decision_at,
                r.hr_decision_by, r.hr_decision_at, r.awaiting_registration, r.registration_confirmed_by, r.registration_confirmed_at, r.created_at AS reg_created_at, r.hours_override AS reg_hours_override, r.withdraw_remark, r.withdrawn_at,
                bl.signed_at AS bond_signed_at, (bl.id IS NOT NULL) AS has_bond_signature,
                t.id AS training_id, t.title, t.description, t.category, t.training_category, t.start_at, t.end_at,
                t.created_by, t.created_by_email, t.created_by_dept, t.provider, t.course_link, t.brochure_url, t.fee_per_pax, r.fee_after_funding, t.mom_mandatory, t.feedback_mandatory, t.cert_validity_years, t.course_format, t.location, t.day_times, t.hours_override, t.initiated_by,
                t.created_at AS training_created_at
         FROM etraining_registration r JOIN etraining_training t ON t.id = r.training_id
         LEFT JOIN etraining_bond_letter bl ON bl.registration_id = r.id
         WHERE r.status = 'pending' AND r.hod_decision_at IS NULL AND lower(r.employee_email) = ANY($1::text[])`,
        [downlineEmails]
      );
      mgrRows = mgrRes.rows;
    }

    var courses = await Promise.all(hrRows.concat(mgrRows).map(async function (row) {
      var employeeEmail = String(row.employee_email || "").toLowerCase();
      var reg = { id: row.reg_id, status: row.reg_status, hod_decision_by: row.hod_decision_by, hod_decision_at: row.hod_decision_at, hr_decision_by: row.hr_decision_by, hr_decision_at: row.hr_decision_at, awaiting_registration: row.awaiting_registration, registration_confirmed_by: row.registration_confirmed_by, registration_confirmed_at: row.registration_confirmed_at, created_at: row.reg_created_at, hours_override: row.reg_hours_override, employee_email: row.employee_email, employee_name: nameByEmail[employeeEmail], has_bond_signature: row.has_bond_signature, bond_signed_at: row.bond_signed_at, withdraw_remark: row.withdraw_remark, withdrawn_at: row.withdrawn_at };
      var training = { id: row.training_id, title: row.title, description: row.description, category: row.category, training_category: row.training_category, start_at: row.start_at, end_at: row.end_at, created_by: row.created_by, created_by_email: row.created_by_email, created_by_dept: row.created_by_dept, provider: row.provider, course_link: row.course_link, brochure_url: row.brochure_url, location: row.location, fee_per_pax: row.fee_per_pax, fee_after_funding: row.fee_after_funding, mom_mandatory: row.mom_mandatory, feedback_mandatory: row.feedback_mandatory, cert_validity_years: row.cert_validity_years, course_format: row.course_format, day_times: row.day_times, initiated_by: row.initiated_by, created_at: row.training_created_at };
      var expectedManager = mgrByEmail[employeeEmail] || "";
      var course = mapCourse(training, reg, expectedManager, hrPicForDept(deptByEmail[employeeEmail]).name);
      // Manager-stage rows (hod_decision_at IS NULL) get a skip-HR prediction; HR-stage rows are
      // already past that point.
      if (!row.hod_decision_at) {
        course.willSkipHr = await willSkipHrForPendingCourse(employeeEmail, training.fee_per_pax || 0, effectiveFee(training), training.start_at);
      }
      // Approve dialog warns when approving takes the employee over budget (user 2026-12-01).
      if (!row.awaiting_registration) {
        var budgetEmp = await findEmployeeByEmail(employeeEmail).catch(function () { return null; });
        if (budgetEmp) course.budgetInfo = await budgetInfoFor(training, budgetEmp).catch(function () { return null; });
      }
      return course;
    }));

    return res.json({ ok: true, courses: courses });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load approvals." });
  }
});

/* Inactive employees can't sign in and self-register, so HR can register a course on their
   behalf instead — used by both POST /api/courses/:trainingId/register (existing course) and
   POST /api/courses' "Myself"-audience path (new course). `requesterUser` is the caller
   (getRequestUser's result); returns {employee} on success or {error} for the caller to surface
   as a 403/400 without ever creating a registration row. */
async function resolveHrOnBehalfTarget(requesterUser, onBehalfEmail) {
  var requester = await findEmployeeByEmail(requesterUser.email);
  if (!requester || roleForEmployee(requester) !== "hr") {
    return { error: "Only HR can register on behalf of another employee." };
  }
  var target = await findEmployeeByEmail(String(onBehalfEmail || "").trim().toLowerCase());
  if (!target) return { error: "Employee not found." };
  if (String(target.status || "").toUpperCase().indexOf("INACTIVE") === -1) {
    return { error: "Only an Inactive employee can be registered this way." };
  }
  return { employee: target };
}

app.post("/api/courses/:trainingId/register", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var trainingRes = await pool.query("SELECT * FROM etraining_training WHERE id = $1", [req.params.trainingId]);
    var training = trainingRes.rows[0];
    if (!training) return res.status(404).json({ ok: false, error: "Course not found." });

    /* Same training-bond requirement as POST /api/courses — registering for an EXISTING open/
       Company course with a fee of $1,200+ needs a signed bond letter too, not just a personally
       self-created course. (Previously only the self-create path enforced this — a real gap,
       since an HR-published open course can carry the same fee.) */
    var b = req.body || {};
    var feePerPax = parseFloat(training.fee_per_pax) || 0;

    // HR can register this course for an Inactive employee instead of themselves (see
    // resolveHrOnBehalfTarget's comment) — everything below (registration row, bond letter,
    // manager-approval email) targets that employee instead of the logged-in HR user.
    var registrantEmail = user.email;
    var employee = null;
    if (b.onBehalfOfEmail) {
      var onBehalf = await resolveHrOnBehalfTarget(user, b.onBehalfOfEmail);
      if (onBehalf.error) return res.status(403).json({ ok: false, error: onBehalf.error });
      employee = onBehalf.employee;
      registrantEmail = employee.email;
    } else {
      // Fetched once, up front, so the bond letter's merge fields (title/department) and the
      // manager-approval email below (which also needs the employee record) share one lookup.
      employee = await findEmployeeByEmail(user.email);
    }
    // Never two active registrations for the same person + course (stale Register button, double click).
    var dupRes = await pool.query(
      "SELECT 1 FROM etraining_registration WHERE training_id = $1 AND lower(employee_email) = lower($2) AND status IN ('pending', 'approved')",
      [req.params.trainingId, registrantEmail]
    );
    if (dupRes.rowCount > 0) {
      return res.status(409).json({ ok: false, error: "Already registered for this course." });
    }
    // Bond amount depends on the registrant's occupation code, so checked once they're known.
    var requiresBond = requiresBondFor(employee, feePerPax);
    if (requiresBond && !b.bondSignature) {
      return res.status(400).json({ ok: false, error: bondRequiredMessage(employee) });
    }

    // New registrations against an EXISTING course inherit its default_notify_mode (set by
    // whoever created the course — HR's "Recap the approval in batch" toggle on a "Company"
    // course, or an employee's same toggle on a personal course others can also register for).
    // See default_notify_mode's migration comment.
    var notifyMode = training.default_notify_mode || "immediate";

    var id = "reg-" + Date.now();
    await pool.query(
      `INSERT INTO etraining_registration (id, training_id, employee_email, status, created_at, notify_mode)
       VALUES ($1, $2, $3, 'pending', now(), $4)`,
      [id, req.params.trainingId, registrantEmail, notifyMode]
    );

    if (requiresBond) {
      var bondPdfBuffer = await buildSignedBondPdf({
        employeeName: employee ? employee.name : user.name,
        employeeEmail: registrantEmail,
        occupationCode: employee && employee.title,
        department: employee && employee.dept,
        companyCode: employee && employee.companyCode,
        courseTitle: training.title,
        courseProvider: training.provider,
        courseStartDate: toDateStr(training.start_at),
        courseEndDate: toDateStr(training.end_at),
        feePerPax: feePerPax,
        signedAt: new Date().toLocaleString("en-SG", { timeZone: "Asia/Singapore" }),
        signaturePngDataUrl: b.bondSignature,
      });
      await pool.query(
        `INSERT INTO etraining_bond_letter (id, registration_id, training_id, employee_email, signature_pdf, signed_at)
         VALUES ($1, $2, $3, $4, $5, now())`,
        ["bond-" + Date.now(), id, req.params.trainingId, registrantEmail, "data:application/pdf;base64," + bondPdfBuffer.toString("base64")]
      );
    }

    // Notification delivery is best-effort, same reasoning as the HR-approval email above — a
    // registration that already succeeded must not be reported as failed over a mail hiccup.
    // Skipped outright when notifyMode is 'daily_recap' (see above) — /api/cron/manager-daily-
    // recap picks it up instead.
    if (notifyMode === "immediate") sendManagerPendingApprovalEmail(training, employee, bondPdfAttachmentFromBuffer(bondPdfBuffer))
      .catch(function (err) {
        console.error("Failed to send manager pending-approval email:", err);
      });
    return res.json({ ok: true, id: id });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to register." });
  }
});

app.post("/api/registrations/:id/:decision", async function (req, res, next) {
  try {
    if (req.params.decision !== "approve" && req.params.decision !== "reject") {
      return next();
    }
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var regRes = await pool.query("SELECT * FROM etraining_registration WHERE id = $1", [req.params.id]);
    var reg = regRes.rows[0];
    if (!reg) return res.status(404).json({ ok: false, error: "Registration not found." });

    var stage = reg.awaiting_registration ? "registration" : (reg.hod_decision_at ? "hr" : "manager");
    var approve = req.params.decision === "approve";
    var nextStage = null;

    /* Who may decide (mirrors GET /api/approvals): never on your own registration; manager stage
       = someone whose reporting downline includes the registrant; HR stage = an HR-role user. */
    if (reg.status !== "pending") {
      return res.status(400).json({ ok: false, error: "This registration is no longer awaiting a decision." });
    }
    var registrantEmail = String(reg.employee_email || "").toLowerCase();
    if (registrantEmail === user.email.toLowerCase()) {
      return res.status(403).json({ ok: false, error: "You can't approve or reject your own registration." });
    }
    var decider = await findEmployeeByEmail(user.email);
    if (!decider) return res.status(403).json({ ok: false, error: "Not authorized." });
    if (stage === "manager") {
      // Direct manager only (not skip-level) — same scope as the /api/approvals manager queue.
      var managesRegistrant = directReportsOf(await getEmployeeDirectory(), user.email).some(function (e) { return String(e.email || "").toLowerCase() === registrantEmail; });
      if (!managesRegistrant) {
        return res.status(403).json({ ok: false, error: "Only the employee's manager can decide at this stage." });
      }
    } else if (roleForEmployee(decider) !== "hr") {
      return res.status(403).json({ ok: false, error: "Only HR can decide at this stage." });
    } else if (stage === "hr" && reg.hod_decision_by && reg.hod_decision_by === user.name) {
      // An HR user who is also the registrant's manager already decided at the manager stage.
      return res.status(403).json({ ok: false, error: "You approved this as manager — HR approval must come from another HR approver." });
    }
    // A reason is now required for every rejection, at either stage — see the Reject flow's
    // reason prompt in index.html, which blocks submission client-side until one is entered; this
    // is the server-side backstop.
    var rejectionReason = String((req.body && req.body.reason) || "").trim();
    if (!approve && !rejectionReason) {
      return res.status(400).json({ ok: false, error: "A rejection reason is required." });
    }

    if (stage === "manager") {
      if (approve) {
        var mgrTrainingRes = await pool.query("SELECT * FROM etraining_training WHERE id = $1", [reg.training_id]);
        var mgrTraining = mgrTrainingRes.rows[0];
        var mgrFeePerPax = parseFloat(mgrTraining && mgrTraining.fee_per_pax) || 0;

        /* Skip-HR rule: a non-bonded course (no bond letter required) that still keeps the
           employee under their SGD 5,000 annual training budget (TARGET_BUDGET — every already-
           approved registration, registered or completed, plus this one — see
           budgetUsedForEmployee's comment) is auto-approved right here at the manager stage, no
           HR step at all. A bonded course, or one that would push the employee over budget, still
           goes to HR as before (the department's HR PIC — see hrPicForDept). */
        // Fee after funding is per registration (this employee's), not the course's.
        var mgrBudgetFee = effectiveFee({ fee_per_pax: mgrTraining && mgrTraining.fee_per_pax, fee_after_funding: reg.fee_after_funding });
        var skipHr = await willSkipHrForPendingCourse(reg.employee_email, mgrFeePerPax, mgrBudgetFee, mgrTraining && mgrTraining.start_at);
        // External + within budget: no HR approval, but HR still has to confirm the registration.
        var mgrToRegistration = skipHr && isExternalCourse(mgrTraining);

        await pool.query(
          mgrToRegistration
            ? "UPDATE etraining_registration SET hod_decision_by = $1, hod_decision_at = now(), awaiting_registration = true WHERE id = $2"
            : skipHr
            ? "UPDATE etraining_registration SET hod_decision_by = $1, hod_decision_at = now(), status = 'approved' WHERE id = $2"
            : "UPDATE etraining_registration SET hod_decision_by = $1, hod_decision_at = now() WHERE id = $2",
          [user.name, reg.id]
        );
        nextStage = mgrToRegistration ? "registration" : (skipHr ? null : "hr");

        // Notification delivery is best-effort, same reasoning as the HR-final-approval email below.
        if (mgrTraining) {
          if (mgrToRegistration) {
            var mgrRegReg = { id: reg.id, hod_decision_by: user.name, hod_decision_at: new Date() };
            findEmployeeByEmail(reg.employee_email)
              .then(function (employee) {
                sendManagerApprovedNotifyEmployeeEmail(mgrTraining, employee, mgrRegReg).catch(function (err) {
                  console.error("Failed to send manager-approved notification email:", err);
                });
                return sendHrRegistrationEmail(mgrRegReg, mgrTraining, employee);
              })
              .catch(function (err) { console.error("Failed to send HR registration email:", err); });
          } else if (skipHr) {
            var autoApprovedReg = Object.assign({}, reg, { hod_decision_by: user.name, hod_decision_at: new Date() });
            /* Skip-HR: HR isn't asked to approve, but the department's HR PIC is CC'd on the
               approval (a plain FYI copy — NOT the calendar invite, see sendApprovalEmail). */
            findEmployeeByEmail(reg.employee_email)
              .then(function (employee) {
                return sendApprovalEmail(autoApprovedReg, mgrTraining, reg.employee_email, {
                  hrCcEmail: hrPicForDept(employee && employee.dept).email,
                  employee: employee,
                });
              })
              .catch(function (err) {
                console.error("Failed to send training approval email:", err);
              });
          } else {
            Promise.all([
              findEmployeeByEmail(reg.employee_email),
              pool.query("SELECT 1 FROM etraining_bond_letter WHERE registration_id = $1", [reg.id]),
            ])
              .then(function (results) {
                var employee = results[0];
                var isBonded = results[1].rowCount > 0;
                var mgrApprovedReg = { id: reg.id, hod_decision_by: user.name, hod_decision_at: new Date() };
                sendManagerApprovedNotifyEmployeeEmail(mgrTraining, employee, mgrApprovedReg).catch(function (err) {
                  console.error("Failed to send manager-approved notification email:", err);
                });
                return sendHrPendingApprovalEmail(mgrApprovedReg, mgrTraining, employee, isBonded);
              })
              .catch(function (err) {
                console.error("Failed to send HR pending-approval email:", err);
              });
          }
        }
      } else {
        await pool.query(
          "UPDATE etraining_registration SET hod_decision_by = $1, hod_decision_at = now(), status = 'rejected', rejection_reason = $2 WHERE id = $3",
          [user.name, rejectionReason, reg.id]
        );
        var mgrRejectTrainingRes = await pool.query("SELECT * FROM etraining_training WHERE id = $1", [reg.training_id]);
        var mgrRejectTraining = mgrRejectTrainingRes.rows[0];
        // Notification delivery is best-effort, same reasoning as the other decision emails.
        if (mgrRejectTraining) {
          findEmployeeByEmail(reg.employee_email)
            .then(function (employee) {
              return sendRejectionEmail(mgrRejectTraining, reg.employee_email, user.name, "Manager", rejectionReason, employee && employee.mgrEmail, reg.id);
            })
            .catch(function (err) {
              console.error("Failed to send rejection email:", err);
            });
        }
      }
    } else {
      /* A bonded registration's HR approval is the bond signatory countersigning the letter: only
         that person may approve it, and only with a drawn signature, which is stamped onto the
         stored letter BEFORE the approval is recorded (so the approval email attaches the fully
         signed copy). Rejecting needs no signature. */
      if (approve) {
        var bondRowRes = await pool.query("SELECT id, signature_pdf FROM etraining_bond_letter WHERE registration_id = $1", [reg.id]);
        var bondRow = bondRowRes.rows[0];
        if (bondRow) {
          if (String(SETTINGS.bondHr.email || "").toLowerCase() !== user.email.toLowerCase()) {
            return res.status(403).json({ ok: false, error: "Only " + SETTINGS.bondHr.name + " can approve this, as the bond letter signatory." });
          }
          var hrSignature = String((req.body && req.body.hrSignature) || "");
          if (hrSignature.indexOf("data:image/png;base64,") !== 0) {
            return res.status(400).json({ ok: false, error: "Please sign the bond letter to approve.", needsHrSignature: true });
          }
          var fallbackSlot = null;
          try {
            var slotTrainingRes = await pool.query("SELECT * FROM etraining_training WHERE id = $1", [reg.training_id]);
            var slotTraining = slotTrainingRes.rows[0];
            var slotEmployee = await findEmployeeByEmail(reg.employee_email);
            if (slotTraining) {
              fallbackSlot = (await buildSignedBondPdf({
                employeeName: slotEmployee ? slotEmployee.name : reg.employee_email,
                occupationCode: slotEmployee && slotEmployee.title,
                department: slotEmployee && slotEmployee.dept,
                companyCode: slotEmployee && slotEmployee.companyCode,
                courseTitle: slotTraining.title,
                courseProvider: slotTraining.provider,
                courseStartDate: toDateStr(slotTraining.start_at),
                courseEndDate: toDateStr(slotTraining.end_at),
                feePerPax: parseFloat(slotTraining.fee_per_pax) || 0,
              })).hrSigSlot;
            }
          } catch (slotErr) { /* only needed for letters without a recorded slot */ }
          var countersigned = await stampHrSignatureOnBondPdf(bondRow.signature_pdf, hrSignature, fallbackSlot);
          await pool.query("UPDATE etraining_bond_letter SET signature_pdf = $1 WHERE id = $2", [countersigned, bondRow.id]);
        }
      }
      var trainingRes = await pool.query("SELECT * FROM etraining_training WHERE id = $1", [reg.training_id]);
      var training = trainingRes.rows[0];
      if (stage === "registration") {
        // HR confirms (or rejects) the actual registration — the final step for External courses.
        await pool.query(
          "UPDATE etraining_registration SET registration_confirmed_by = $1, registration_confirmed_at = now(), awaiting_registration = false, status = $2, rejection_reason = $3 WHERE id = $4",
          [user.name, approve ? "approved" : "rejected", approve ? null : rejectionReason, reg.id]
        );
      } else if (approve && isExternalCourse(training)) {
        // External course: HR's approval moves it on to "Awaiting HR Registration", not final yet.
        await pool.query(
          "UPDATE etraining_registration SET hr_decision_by = $1, hr_decision_at = now(), awaiting_registration = true WHERE id = $2",
          [user.name, reg.id]
        );
        nextStage = "registration";
        var hrRegReg = Object.assign({}, reg, { hr_decision_by: user.name, hr_decision_at: new Date() });
        findEmployeeByEmail(reg.employee_email)
          .then(function (employee) { return sendHrRegistrationEmail(hrRegReg, training, employee); })
          .catch(function (err) { console.error("Failed to send HR registration email:", err); });
        return res.json({ ok: true, skipHr: false, nextStage: nextStage });
      } else {
        await pool.query(
          "UPDATE etraining_registration SET hr_decision_by = $1, hr_decision_at = now(), status = $2, rejection_reason = $3 WHERE id = $4",
          [user.name, approve ? "approved" : "rejected", approve ? null : rejectionReason, reg.id]
        );
      }
      // Notification delivery is best-effort: a decision that already succeeded must not be
      // reported as failed just because the calendar-invite/rejection email didn't go out.
      if (training) {
        if (approve) {
          // reg was fetched BEFORE the UPDATE above, so it doesn't yet carry this decision's own
          // hr_decision_by/at (same staleness reg.hod_decision_at above always had it, from the
          // earlier manager decision) — patch those two fields on for the email's own rows.
          var approvedReg = stage === "registration" ? reg : Object.assign({}, reg, { hr_decision_by: user.name, hr_decision_at: new Date() });
          // The department's HR PIC gets the approval copy on this path too (not just skip-HR).
          findEmployeeByEmail(reg.employee_email)
            .then(function (employee) {
              return sendApprovalEmail(approvedReg, training, reg.employee_email, {
                hrCcEmail: hrPicForDept(employee && employee.dept).email,
                employee: employee,
              });
            })
            .catch(function (err) {
              console.error("Failed to send training approval email:", err);
            });
        } else {
          findEmployeeByEmail(reg.employee_email)
            .then(function (employee) {
              return sendRejectionEmail(training, reg.employee_email, user.name, "HR", rejectionReason, employee && employee.mgrEmail, reg.id);
            })
            .catch(function (err) {
              console.error("Failed to send rejection email:", err);
            });
        }
      }
    }

    // skipHr is only ever set (and only meaningful) on a manager-stage approval — lets the client
    // render the real outcome (Registered vs. Awaiting HR Approval) immediately instead of
    // guessing "always goes to HR next", which used to leave a stale "Awaiting HR Approval" stuck
    // on an approving manager's screen once a skip-HR'd registration finalizes and drops out of
    // their own Pending My Approval scope (see patchAfterDecision in index.html).
    return res.json({ ok: true, skipHr: typeof skipHr !== "undefined" ? !!skipHr : false, nextStage: nextStage });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to record decision." });
  }
});

/* HR / Dept Admin removes an employee from a course (user 2026-12-01) — from Course Library's
   Registered Employees panel. Same end state as a withdrawal (status 'withdrawn', row kept for
   history/reports), with the remover + reason in withdraw_remark. No email is sent. */
app.post("/api/registrations/:id/remove", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });
    var requester = await findEmployeeByEmail(user.email);
    if (!requester || ["hr", "admin"].indexOf(roleForEmployee(requester)) === -1) {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }
    var reason = String((req.body && req.body.reason) || "").trim();
    if (!reason) return res.status(400).json({ ok: false, error: "A reason is required." });
    var regRes = await pool.query("SELECT id, status FROM etraining_registration WHERE id = $1", [req.params.id]);
    var reg = regRes.rows[0];
    if (!reg) return res.status(404).json({ ok: false, error: "Registration not found." });
    if (reg.status !== "pending" && reg.status !== "approved") {
      return res.status(400).json({ ok: false, error: "This registration is no longer active." });
    }
    var upd = await pool.query(
      `UPDATE etraining_registration
       SET status = 'withdrawn', withdrawn_from_status = status, withdrawn_at = now(), awaiting_registration = false, withdraw_remark = $1
       WHERE id = $2 AND status = $3`,
      ["Removed by " + (requester.name || user.email) + ": " + reason, reg.id, reg.status]
    );
    if (upd.rowCount === 0) return res.status(409).json({ ok: false, error: "This registration just changed — please refresh." });
    return res.json({ ok: true });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to remove the employee." });
  }
});

/* Self-service withdrawal — the registrant giving up an approved ("registered") seat or a request
   still pending manager/HR approval, distinct from a manager/HR "reject" (by someone else). Only
   the registrant themselves may withdraw their own registration, and only while it's still upcoming
   (status pending/approved with the course not yet over) — a completed course has already happened
   and can't be un-attended. The registration row is kept (status set to 'withdrawn', previous
   status in withdrawn_from_status) rather than deleted, so History still shows an accurate record.
   A withdrawn pending request simply drops out of the approver's queue (/api/approvals is
   pending-only); the approver is told by the withdrawal email. */
app.post("/api/registrations/:id/withdraw", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var regRes = await pool.query(
      `SELECT r.*, t.end_at, (bl.id IS NOT NULL) AS has_bond_signature
       FROM etraining_registration r JOIN etraining_training t ON t.id = r.training_id
       LEFT JOIN etraining_bond_letter bl ON bl.registration_id = r.id
       WHERE r.id = $1`,
      [req.params.id]
    );
    var reg = regRes.rows[0];
    if (!reg) return res.status(404).json({ ok: false, error: "Registration not found." });
    if (String(reg.employee_email).toLowerCase() !== user.email.toLowerCase()) {
      return res.status(403).json({ ok: false, error: "You can only withdraw your own registration." });
    }
    var isPast = reg.end_at && new Date(reg.end_at).getTime() < Date.now();
    if ((reg.status !== "approved" && reg.status !== "pending") || isPast) {
      return res.status(400).json({ ok: false, error: "This registration can no longer be withdrawn." });
    }

    // A remark is required (see the Withdraw prompt in index.html) and goes into the manager email.
    var remark = String((req.body && req.body.remark) || "").trim();
    if (!remark) {
      return res.status(400).json({ ok: false, error: "A withdrawal remark is required." });
    }

    // status in the WHERE guards against an approve/reject landing between the SELECT and here.
    var upd = await pool.query(
      `UPDATE etraining_registration SET status = 'withdrawn', withdraw_remark = $1, withdrawn_from_status = $3, withdrawn_at = now()
       WHERE id = $2 AND status = $3`,
      [remark, reg.id, reg.status]
    );
    if (!upd.rowCount) {
      return res.status(409).json({ ok: false, error: "This registration was just updated — please refresh and try again." });
    }
    var wasPending = reg.status === "pending";
    var waitingOnHr = wasPending && !!reg.hod_decision_at;

    // Notification delivery is best-effort, same reasoning as the other decision emails.
    Promise.all([
      pool.query("SELECT * FROM etraining_training WHERE id = $1", [reg.training_id]),
      findEmployeeByEmail(reg.employee_email),
    ])
      .then(function (results) {
        var training = results[0].rows[0];
        if (!training) return;
        var employee = results[1] || { email: reg.employee_email };
        // Request was sitting in an HR PIC's queue — let them know too (same PIC rule as /api/approvals).
        var hrEmail = waitingOnHr ? (reg.has_bond_signature && !reg.awaiting_registration ? SETTINGS.bondHr.email : hrPicForDept(employee.dept).email) : null;
        return sendWithdrawalEmail(training, employee, remark, reg.id, wasPending, hrEmail);
      })
      .catch(function (err) { console.error("Withdrawal email failed:", err); });

    return res.json({ ok: true });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to withdraw." });
  }
});

/* Self-service edit + resubmit — the registrant fixing up a personal ("Myself") course that a
   manager or HR rejected, and sending it back through the approval chain from scratch. Only the
   registrant themselves may do this, and only while their own registration is still 'rejected'
   (same guard as withdraw/register, mirrored here). Edits the training row's own details (same
   fields POST /api/courses accepts) exactly like the HR-only PUT /api/courses/:trainingId does,
   then clears every prior decision on the registration and puts it back to 'pending' so it starts
   again at the manager stage — same as a brand-new submission. */
app.post("/api/registrations/:id/resubmit", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var regRes = await pool.query("SELECT * FROM etraining_registration WHERE id = $1", [req.params.id]);
    var reg = regRes.rows[0];
    if (!reg) return res.status(404).json({ ok: false, error: "Registration not found." });
    if (String(reg.employee_email).toLowerCase() !== user.email.toLowerCase()) {
      return res.status(403).json({ ok: false, error: "You can only resubmit your own course." });
    }
    if (reg.status !== "rejected") {
      return res.status(400).json({ ok: false, error: "Only a rejected course can be resubmitted." });
    }

    var b = req.body || {};
    var range = courseRange(b);
    var startAt = range.startAt;
    var endAt = range.endAt;
    var category = categoryOf(b);

    var feePerPax = parseFloat(b.feePerPax) || 0;
    var bondRes = await pool.query("SELECT 1 FROM etraining_bond_letter WHERE registration_id = $1", [reg.id]);
    var alreadyBonded = bondRes.rowCount > 0;
    var resubmitter = await findEmployeeByEmail(user.email).catch(function () { return null; });
    var requiresBond = !alreadyBonded && requiresBondFor(resubmitter, feePerPax);
    if (requiresBond && !b.bondSignature) {
      return res.status(400).json({ ok: false, error: bondRequiredMessage(resubmitter) });
    }

    await pool.query(
      `UPDATE etraining_training
       SET title=$1, description=$2, category=$3, start_at=$4, end_at=$5, duration_hours=$6,
           provider=$7, course_link=$8, brochure_url=$9, fee_per_pax=$10, training_category=COALESCE($11, training_category),
           course_format=$13, day_times=$14::jsonb,
           location = CASE WHEN $16::boolean THEN $15 ELSE location END,
           hours_override = CASE WHEN start_at IS DISTINCT FROM $4::timestamptz OR end_at IS DISTINCT FROM $5::timestamptz
             OR day_times IS DISTINCT FROM $14::jsonb THEN NULL ELSE hours_override END
       WHERE id=$12`,
      [
        b.title || "Untitled course",
        b.description || "",
        b.courseType || "Internal",
        startAt,
        endAt,
        range.hours,
        b.provider || "",
        b.courseLink || "",
        b.brochureUrl || "",
        feePerPax,
        category,
        reg.training_id,
        courseFormatOf(b),
        range.dayTimesJson,
        locationOf(b),
        Object.prototype.hasOwnProperty.call(b, "location"),
      ]
    );

    if (requiresBond) {
      var creatorEmployee = await findEmployeeByEmail(user.email).catch(function () { return null; });
      var bondPdfBuffer = await buildSignedBondPdf({
        employeeName: user.name,
        employeeEmail: user.email,
        occupationCode: creatorEmployee && creatorEmployee.title,
        department: creatorEmployee && creatorEmployee.dept,
        companyCode: creatorEmployee && creatorEmployee.companyCode,
        courseTitle: b.title || "Untitled course",
        courseProvider: b.provider,
        courseStartDate: toDateStr(startAt),
        courseEndDate: toDateStr(endAt),
        feePerPax: feePerPax,
        signedAt: new Date().toLocaleString("en-SG", { timeZone: "Asia/Singapore" }),
        signaturePngDataUrl: b.bondSignature,
      });
      await pool.query(
        `INSERT INTO etraining_bond_letter (id, registration_id, training_id, employee_email, signature_pdf, signed_at)
         VALUES ($1, $2, $3, $4, $5, now())`,
        ["bond-" + Date.now(), reg.id, reg.training_id, user.email, "data:application/pdf;base64," + bondPdfBuffer.toString("base64")]
      );
    }

    await pool.query(
      `UPDATE etraining_registration
       SET status = 'pending', rejection_reason = NULL,
           hod_decision_by = NULL, hod_decision_at = NULL,
           hr_decision_by = NULL, hr_decision_at = NULL,
           hod_reminder_sent_at = now()
       WHERE id = $1`,
      [reg.id]
    );

    var trainingRes = await pool.query("SELECT * FROM etraining_training WHERE id = $1", [reg.training_id]);
    var employee = await findEmployeeByEmail(user.email).catch(function () { return null; });
    // Notification delivery is best-effort, same reasoning as every other decision/submission email.
    sendManagerPendingApprovalEmail(trainingRes.rows[0], employee, requiresBond ? bondPdfAttachmentFromBuffer(bondPdfBuffer) : null)
      .catch(function (err) {
        console.error("Failed to send manager pending-approval email:", err);
      });

    return res.json({ ok: true, id: reg.training_id });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to resubmit course." });
  }
});

/* Plain, unsigned bond agreement template — linked from the sign dialog so the employee can
   read the actual terms as a real document before signing, instead of inline page text. Public
   (no X-User-Email check): it's a generic template with no personal data, same trust level as
   the static logo assets. Takes an optional ?email= (not an auth check, just which company-code
   letterhead to preview) so the link shows the same letterhead the signed copy will use; falls
   back to the default template if omitted or unresolvable. */
app.get("/api/bond-template.pdf", async function (req, res) {
  try {
    var previewEmployee = req.query.email ? await findEmployeeByEmail(String(req.query.email)).catch(function () { return null; }) : null;
    var buffer = await buildBondTemplatePdf(previewEmployee && previewEmployee.companyCode);
    res.setHeader("Content-Type", "application/pdf");
    res.setHeader("Content-Disposition", 'inline; filename="training-bond-template.pdf"');
    return res.send(buffer);
  } catch (err) {
    console.error(err);
    return res.status(500).send("Failed to generate bond template.");
  }
});

/* Pre-filled, UNSIGNED bond letter shown inline in the sign dialog — the exact letter the
   employee is about to sign (same buildSignedBondPdf() + same registrant/course resolution as the
   three signing routes), just without the signature image. Body is either {trainingId} (Register
   on an existing course) or the Add Course form fields {title, provider, dateFrom, timeFrom,
   dateTo, timeTo, feePerPax}; optional onBehalfOfEmail (HR registering an Inactive employee). */
app.post("/api/bond-preview.pdf", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });
    var b = req.body || {};

    var employee;
    if (b.onBehalfOfEmail) {
      var onBehalf = await resolveHrOnBehalfTarget(user, b.onBehalfOfEmail);
      if (onBehalf.error) return res.status(403).json({ ok: false, error: onBehalf.error });
      employee = onBehalf.employee;
    } else {
      employee = await findEmployeeByEmail(user.email).catch(function () { return null; });
    }

    var course;
    if (b.trainingId) {
      var tRes = await pool.query("SELECT * FROM etraining_training WHERE id = $1", [b.trainingId]);
      var training = tRes.rows[0];
      if (!training) return res.status(404).json({ ok: false, error: "Course not found." });
      course = { title: training.title, provider: training.provider, startAt: training.start_at, endAt: training.end_at, feePerPax: parseFloat(training.fee_per_pax) || 0 };
    } else {
      course = {
        title: b.title || "Untitled course",
        provider: b.provider,
        startAt: courseRange(b).startAt,
        endAt: courseRange(b).endAt,
        feePerPax: parseFloat(b.feePerPax) || 0,
      };
    }

    var buffer = await buildSignedBondPdf({
      employeeName: employee ? employee.name : user.name,
      occupationCode: employee && employee.title,
      department: employee && employee.dept,
      companyCode: employee && employee.companyCode,
      courseTitle: course.title,
      courseProvider: course.provider,
      courseStartDate: toDateStr(course.startAt),
      courseEndDate: toDateStr(course.endAt),
      feePerPax: course.feePerPax,
      signaturePngDataUrl: null,
    });
    res.setHeader("Content-Type", "application/pdf");
    res.setHeader("Content-Disposition", 'inline; filename="training-bond-letter.pdf"');
    return res.send(buffer);
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to generate bond letter." });
  }
});

/* Settings page (HR only for writes). GET is open to any signed-in user since the client needs
   the targets, categories and bond threshold to render; nothing in it is sensitive. */
async function requireHrRequester(req, res) {
  var user = await getRequestUser(req);
  if (!user) { res.status(400).json({ ok: false, error: "Missing X-User-Email header" }); return null; }
  var requester = await findEmployeeByEmail(user.email);
  if (!requester || roleForEmployee(requester) !== "hr") { res.status(403).json({ ok: false, error: "Not authorized." }); return null; }
  return user;
}
/* Renders a draft's bond letter to catch wording the PDF can't hold — characters outside the
   Helvetica (WinAnsi) set, or text long enough to run into the letterhead footer. Returns the
   PDF buffer, or throws an Error with a user-facing message. */
async function renderBondDraftOrThrow(draft, companyCode) {
  var buffer;
  try {
    buffer = await buildBondTemplatePdf(companyCode, draft);
  } catch (err) {
    if (/cannot encode|WinAnsi/i.test(String(err && err.message))) {
      throw userFacingError("The bond letter contains characters the PDF can't display (e.g. emoji or non-Latin text). Please remove them.");
    }
    throw err;
  }
  if (buffer.overflowsFooter) {
    throw userFacingError("The bond letter wording is too long to fit on one page — it would overlap the letterhead footer. Please shorten it.");
  }
  return buffer;
}

/* {key: {by, at}} for every saved settings row — the Settings page shows "Last updated" per sub
   page (the latest of that page's keys). */
async function settingsUpdatedMeta() {
  var meta = await pool.query("SELECT key, updated_by, updated_at FROM etraining_settings");
  var out = {};
  meta.rows.forEach(function (r) { out[r.key] = { by: r.updated_by || "", at: toIsoMinute(r.updated_at) || "" }; });
  return out;
}

app.get("/api/settings", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });
    return res.json({
      ok: true,
      settings: SETTINGS,
      defaults: SETTINGS_DEFAULTS,
      bondPlaceholders: BOND_PLACEHOLDERS,
      updated: await settingsUpdatedMeta(),
    });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load settings." });
  }
});

app.put("/api/settings", async function (req, res) {
  var client;
  try {
    var user = await requireHrRequester(req, res);
    if (!user) return;
    await loadSettings(); // merge onto the latest saved values, not this instance's cached copy
    var body = req.body || {};
    // Each Settings sub page saves only its own keys, so only those get written / stamped.
    var keysToSave = SETTINGS_KEYS.filter(function (k) { return body[k] !== undefined; });
    if (!keysToSave.length) return res.status(400).json({ ok: false, error: "Nothing to save." });
    var next;
    try {
      next = normalizeSettings(body);
      var PERSON_LABELS = { hrPicDefault: "Corporate HR PIC", hrPicMppl: "MPPL HR PIC", bondHr: "HR signatory" };
      for (var p = 0; p < SETTINGS_PERSON_KEYS.length; p++) {
        var pk = SETTINGS_PERSON_KEYS[p];
        var resolved = await resolveSettingsPerson(pk, next[pk].email);
        // A newly chosen person must exist in the Employee List (that's where the name comes from).
        if (!resolved.inUserList && resolved.email !== SETTINGS[pk].email) {
          throw userFacingError(PERSON_LABELS[pk] + " " + resolved.email + " is not in the Employee List.");
        }
        next[pk] = resolved;
      }
      if (body.bondLetter !== undefined || body.bondHr !== undefined) {
        await renderBondDraftOrThrow({ bondLetter: next.bondLetter, bondHr: next.bondHr }, null);
      }
      SETTINGS_PERSON_KEYS.forEach(function (k) { next[k] = { email: next[k].email }; }); // stored as email only
    } catch (err) {
      if (err.userFacing) return res.status(400).json({ ok: false, error: err.message });
      throw err;
    }
    client = await pool.connect();
    await client.query("BEGIN");
    // Targets/budgets changing: freeze the values in force so far for past years (last year's
    // row — only the first change this year writes it), so old reports keep old KPI/budget.
    var oldTargets = targetSnapshot(SETTINGS);
    if (JSON.stringify(oldTargets) !== JSON.stringify(targetSnapshot(next))) {
      await client.query(
        `INSERT INTO etraining_target_history (year, value, saved_by) VALUES ($1, $2::jsonb, $3) ON CONFLICT (year) DO NOTHING`,
        [sgtYear() - 1, JSON.stringify(oldTargets), user.email]
      );
    }
    for (var i = 0; i < keysToSave.length; i++) {
      var key = keysToSave[i];
      await client.query(
        `INSERT INTO etraining_settings (key, value, updated_by, updated_at) VALUES ($1, $2::jsonb, $3, now())
         ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_by = EXCLUDED.updated_by, updated_at = now()
         WHERE etraining_settings.value IS DISTINCT FROM EXCLUDED.value`,
        [key, JSON.stringify(next[key]), user.email]
      );
    }
    await client.query("COMMIT");
    await loadSettings();
    console.log("Settings updated by " + user.email + ": " + keysToSave.join(", "));
    return res.json({ ok: true, settings: SETTINGS, updated: await settingsUpdatedMeta() });
  } catch (err) {
    if (client) { try { await client.query("ROLLBACK"); } catch (e) { /* ignore */ } }
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to save settings." });
  } finally {
    if (client) client.release();
  }
});

/* Renders the bond letter template from the Settings page's current (unsaved) form values, so HR
   can check the wording/layout before saving. Body: { bondLetter, bondHr, companyCode }. */
app.post("/api/settings/bond-preview", async function (req, res) {
  try {
    var user = await requireHrRequester(req, res);
    if (!user) return;
    var b = req.body || {};
    var buffer;
    try {
      var draft = normalizeSettings({ bondLetter: b.bondLetter, bondHr: b.bondHr });
      var draftSignatory = await resolveSettingsPerson("bondHr", draft.bondHr.email);
      buffer = await renderBondDraftOrThrow({ bondLetter: draft.bondLetter, bondHr: draftSignatory }, b.companyCode);
    } catch (err) {
      if (err.userFacing) return res.status(400).json({ ok: false, error: err.message });
      throw err;
    }
    res.setHeader("Content-Type", "application/pdf");
    res.setHeader("Content-Disposition", 'inline; filename="bond-letter-preview.pdf"');
    return res.send(buffer);
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to render preview." });
  }
});

app.post("/api/courses", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var b = req.body || {};
    var trainingId = "training-" + Date.now();
    var range = courseRange(b);
    var startAt = range.startAt;
    var endAt = range.endAt;

    var category = categoryOf(b) || "";

    /* Snapshotted at creation time (not resolved live at read time) so the Overview page's
       "created by my department" highlight/sort still reflects who actually created the course
       even if the creator later moves departments or leaves the directory entirely. */
    var creatorEmployee = await findEmployeeByEmail(user.email).catch(function () { return null; });
    var createdByDept = (creatorEmployee && creatorEmployee.dept) || "";
    // Company (catalog) courses: HR and Admin only.
    if (b.forCompany) {
      var creatorRole = creatorEmployee ? roleForEmployee(creatorEmployee) : "user";
      if (creatorRole !== "hr" && creatorRole !== "admin") {
        return res.status(403).json({ ok: false, error: "Only HR or Dept Admin can add a course for the company." });
      }
    }

    // HR can submit this "Myself"-audience course as a registration for an Inactive employee
    // instead of themselves (see resolveHrOnBehalfTarget's comment) — created_by/created_by_dept
    // above stay the actual creator (HR); only the auto-registration below (bond letter,
    // registration row, manager-approval email) targets the Inactive employee.
    var registrantEmployee = creatorEmployee;
    var registrantEmail = user.email;
    if (!b.forCompany && b.onBehalfOfEmail) {
      var onBehalf = await resolveHrOnBehalfTarget(user, b.onBehalfOfEmail);
      if (onBehalf.error) return res.status(403).json({ ok: false, error: onBehalf.error });
      registrantEmployee = onBehalf.employee;
      registrantEmail = registrantEmployee.email;
    }

    /* Training bond: a personal ("Myself") course with a fee of $1,200 or more requires the
       submitter to have signed a bond letter (drawn signature, captured client-side as a PNG
       data URL) before the course/registration is created at all — enforced here, not just in
       the UI, since every other role/permission check in this app is likewise re-verified
       server-side despite already being gated client-side. Doesn't apply to "Company" courses,
       which have no individual registrant to bond. */
    var feePerPax = parseFloat(b.feePerPax) || 0;
    var requiresBond = !b.forCompany && requiresBondFor(registrantEmployee, feePerPax);
    if (requiresBond && !b.bondSignature) {
      return res.status(400).json({ ok: false, error: bondRequiredMessage(registrantEmployee) });
    }
    /* The stored "signature" is actually the whole signed PDF (agreement text + course/employee
       details + the drawn signature image embedded in it) — self-contained and re-viewable on
       its own, not just the bare signature image. Built here, before the training/registration
       rows exist, since it only needs the request body + requester identity, not their ids. */
    var bondSignedPdfDataUrl = null;
    if (requiresBond) {
      var bondPdfBuffer = await buildSignedBondPdf({
        employeeName: registrantEmployee ? registrantEmployee.name : user.name,
        employeeEmail: registrantEmail,
        occupationCode: registrantEmployee && registrantEmployee.title,
        department: registrantEmployee && registrantEmployee.dept,
        companyCode: registrantEmployee && registrantEmployee.companyCode,
        courseTitle: b.title || "Untitled course",
        courseProvider: b.provider,
        courseStartDate: toDateStr(startAt),
        courseEndDate: toDateStr(endAt),
        feePerPax: feePerPax,
        signedAt: new Date().toLocaleString("en-SG", { timeZone: "Asia/Singapore" }),
        signaturePngDataUrl: b.bondSignature,
      });
      bondSignedPdfDataUrl = "data:application/pdf;base64," + bondPdfBuffer.toString("base64");
    }

    // Course-level default for future registrations against THIS training (see
    // default_notify_mode's migration comment) — applies whether it's a "Company" course
    // (which has no registration of its own yet, only ones added later via Register) or a
    // personal course another employee discovers and registers for down the line.
    var defaultNotifyMode = b.dailyRecap ? "daily_recap" : "immediate";
    await pool.query(
      `INSERT INTO etraining_training (id, title, description, category, start_at, end_at, duration_hours, created_by, status, provider, course_link, brochure_url, fee_per_pax, initiated_by, training_category, created_by_dept, default_notify_mode, course_format, day_times, created_by_email, location)
       VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12, $13, $14, $15, $16, $17, $18, $19::jsonb, $20, $21)`,
      [
        trainingId,
        b.title || "Untitled course",
        b.description || "",
        b.courseType || "Internal",
        startAt,
        endAt,
        range.hours,
        user.name,
        b.forCompany ? "open" : "internal",
        b.provider || "",
        b.courseLink || "",
        b.brochureUrl || "",
        b.feePerPax || 0,
        b.forCompany ? "HR" : "Employee",
        category,
        createdByDept,
        defaultNotifyMode,
        courseFormatOf(b),
        range.dayTimesJson,
        user.email,
        locationOf(b),
      ]
    );

    // MOM mandatory flag + certificate validity — HR "Company" courses only.
    if (b.forCompany && b.momMandatory) {
      var momRequester = await findEmployeeByEmail(user.email);
      var momYears = parseInt(b.certValidityYears, 10);
      var momRole = momRequester ? roleForEmployee(momRequester) : "";
      if ((momRole === "hr" || momRole === "admin") && momYears >= 1) {
        await pool.query("UPDATE etraining_training SET mom_mandatory = true, cert_validity_years = $1 WHERE id = $2", [momYears, trainingId]);
      }
    }

    // "Feedback is mandatory" tick — HR "Company" courses only: stored as true/false so it alone
    // decides (see isFeedbackRequired). Every other course leaves it NULL (follows course type).
    if (b.forCompany) {
      var fbRequester = await findEmployeeByEmail(user.email);
      if (fbRequester && roleForEmployee(fbRequester) === "hr") {
        await pool.query("UPDATE etraining_training SET feedback_mandatory = $1 WHERE id = $2", [!!b.feedbackMandatory, trainingId]);
      }
    }

    /* "Myself" (HR opting out of the open-catalog toggle, or any non-HR employee who never sees
       the toggle at all) auto-registers the submitter and sends the course through the normal
       manager-then-HR approval workflow — mirrors registering for an open course, just skipping
       the manual "Register" click since the submitter obviously wants to attend their own course. */
    if (!b.forCompany) {
      var newRegId = "reg-" + Date.now();
      // 'daily_recap' (from the Add Course modal's "Recap the approval in batch" toggle) skips
      // the immediate sendManagerPendingApprovalEmail below entirely — /api/cron/manager-daily-
      // recap picks it up instead, on its own schedule. See notify_mode's migration comment.
      // Same value as defaultNotifyMode above (this registration IS the course's first one).
      var notifyMode = defaultNotifyMode;
      await pool.query(
        `INSERT INTO etraining_registration (id, training_id, employee_email, status, created_at, notify_mode)
         VALUES ($1, $2, $3, 'pending', now(), $4)`,
        [newRegId, trainingId, registrantEmail, notifyMode]
      );
      if (requiresBond) {
        await pool.query(
          `INSERT INTO etraining_bond_letter (id, registration_id, training_id, employee_email, signature_pdf, signed_at)
           VALUES ($1, $2, $3, $4, $5, now())`,
          ["bond-" + Date.now(), newRegId, trainingId, registrantEmail, bondSignedPdfDataUrl]
        );
      }
      // Notification delivery is best-effort, same reasoning as the direct-register endpoint —
      // already-built inline from the request body rather than re-querying the row we just wrote.
      // Skipped outright when notifyMode is 'daily_recap' (see above). registrantEmployee is
      // already the right record (self or the on-behalf-of Inactive employee) — no extra lookup.
      if (notifyMode === "immediate") Promise.resolve(registrantEmployee)
        .then(function (employee) {
          var training = { title: b.title || "Untitled course", description: b.description || "", provider: b.provider || "", start_at: startAt, end_at: endAt, day_times: range.dayTimes, fee_per_pax: feePerPax };
          return sendManagerPendingApprovalEmail(training, employee, bondPdfAttachmentFromDataUrl(bondSignedPdfDataUrl));
        })
        .catch(function (err) {
          console.error("Failed to send manager pending-approval email:", err);
        });
    }

    // Company course → PLG Learning calendar. Awaited (so the event id is stored before
    // responding) but never throws — see syncCompanyCourseToCalendar.
    if (b.forCompany) await syncCompanyCourseToCalendar(trainingId);

    return res.json({ ok: true, id: trainingId });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to create course." });
  }
});

/* Creator-only delete. Courses from before created_by_email existed fall back to the creator's
   name (created_by). Removes the course with every registration and attached record (bond
   letters, certificates, surveys, feedback files, MOM reminders), plus its PLG Learning
   calendar event if it has one. */
app.delete("/api/courses/:trainingId", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var tRes = await pool.query("SELECT * FROM etraining_training WHERE id = $1", [req.params.trainingId]);
    var t = tRes.rows[0];
    if (!t) return res.status(404).json({ ok: false, error: "Course not found." });
    var isCreator = t.created_by_email
      ? String(t.created_by_email).toLowerCase() === user.email
      : String(t.created_by || "").trim().toLowerCase() === String(user.name || "").trim().toLowerCase();
    if (!isCreator) return res.status(403).json({ ok: false, error: "Only the person who created this course can delete it." });

    var client = await pool.connect();
    try {
      await client.query("BEGIN");
      var regIds = (await client.query("SELECT id FROM etraining_registration WHERE training_id = $1", [t.id])).rows.map(function (r) { return r.id; });
      if (regIds.length) {
        await client.query("DELETE FROM etraining_mom_reminder WHERE registration_id = ANY($1::text[])", [regIds]);
        await client.query("DELETE FROM etraining_certificate WHERE registration_id = ANY($1::text[])", [regIds]);
        await client.query("DELETE FROM etraining_survey WHERE registration_id = ANY($1::text[])", [regIds]);
        await client.query("DELETE FROM etraining_bond_letter WHERE registration_id = ANY($1::text[])", [regIds]);
      }
      await client.query("DELETE FROM etraining_feedback_file WHERE training_id = $1", [t.id]);
      await client.query("DELETE FROM etraining_registration WHERE training_id = $1", [t.id]);
      await client.query("DELETE FROM etraining_training WHERE id = $1", [t.id]);
      await client.query("COMMIT");
    } catch (err) {
      await client.query("ROLLBACK").catch(function () {});
      throw err;
    } finally {
      client.release();
    }

    // Calendar cleanup is best-effort — the course is already gone either way.
    if (t.gcal_event_id && GCAL_SUBJECT) {
      getCalendarAccessToken()
        .then(function (token) {
          return fetch("https://www.googleapis.com/calendar/v3/calendars/" + encodeURIComponent(GCAL_CALENDAR_ID) + "/events/" + encodeURIComponent(t.gcal_event_id),
            { method: "DELETE", headers: { Authorization: "Bearer " + token } });
        })
        .catch(function (err) { console.error("PLG Learning calendar delete failed for " + t.id + ":", err.message || err); });
    }
    console.log("Course " + t.id + " deleted by " + user.email + " (" + regIds.length + " registrations)");
    return res.json({ ok: true, registrationsRemoved: regIds.length });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to delete course." });
  }
});

/* HR-only edit of an existing course's details — deliberately does not touch status, created_by,
   or initiated_by, so editing never changes who created it or its open/internal state. */
app.put("/api/courses/:trainingId", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    if (!requester || roleForEmployee(requester) !== "hr") {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }

    var b = req.body || {};
    var range = courseRange(b);
    var startAt = range.startAt;
    var endAt = range.endAt;
    var category = categoryOf(b);
    var result = await pool.query(
      `UPDATE etraining_training
       SET title=$1, description=$2, category=$3, start_at=$4, end_at=$5, duration_hours=$6,
           provider=$7, course_link=$8, brochure_url=$9, fee_per_pax=$10, training_category=COALESCE($11, training_category),
           fee_after_funding = CASE WHEN $14::boolean THEN $13::numeric ELSE fee_after_funding END,
           course_format = CASE WHEN $16::boolean THEN $15 ELSE course_format END,
           day_times = $17::jsonb,
           location = CASE WHEN $19::boolean THEN $18 ELSE location END,
           -- migrated old-system hours only hold while the schedule is unchanged
           hours_override = CASE WHEN start_at IS DISTINCT FROM $4::timestamptz OR end_at IS DISTINCT FROM $5::timestamptz
             OR day_times IS DISTINCT FROM $17::jsonb THEN NULL ELSE hours_override END
       WHERE id=$12`,
      [
        b.title || "Untitled course",
        b.description || "",
        b.courseType || "Internal",
        startAt,
        endAt,
        range.hours,
        b.provider || "",
        b.courseLink || "",
        b.brochureUrl || "",
        b.feePerPax || 0,
        category,
        req.params.trainingId,
        // Course-level fee after funding is retired (it's per registration now — see effectiveFee);
        // never written here, even if an old client still sends feeAfterFunding.
        null,
        false,
        courseFormatOf(b),
        Object.prototype.hasOwnProperty.call(b, "courseFormat"),
        range.dayTimesJson,
        locationOf(b),
        Object.prototype.hasOwnProperty.call(b, "location"),
      ]
    );

    if (result.rowCount === 0) return res.status(404).json({ ok: false, error: "Course not found." });

    if (Object.prototype.hasOwnProperty.call(b, "momMandatory")) {
      var editMomYears = parseInt(b.certValidityYears, 10);
      var isMom = !!b.momMandatory && editMomYears >= 1;
      await pool.query(
        "UPDATE etraining_training SET mom_mandatory = $1, cert_validity_years = $2 WHERE id = $3",
        [isMom, isMom ? editMomYears : null, req.params.trainingId]
      );
    }
    // HR Edit of a Company course can change the "Feedback is mandatory" tick.
    if (Object.prototype.hasOwnProperty.call(b, "feedbackMandatory")) {
      await pool.query("UPDATE etraining_training SET feedback_mandatory = $1 WHERE id = $2", [!!b.feedbackMandatory, req.params.trainingId]);
    }

    // Keeps a Company course's PLG Learning calendar event in step with the edit (no-op otherwise).
    await syncCompanyCourseToCalendar(req.params.trainingId);

    return res.json({ ok: true, id: req.params.trainingId });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to update course." });
  }
});

/* Shared by GET /api/report and the quarterly HOD-report cron below, so both work off identical
   completed/upcoming/pending/rejected aggregation logic instead of two copies that could drift.
   `year`, when given, scopes every count/hour to that one calendar year (by the course's
   start_at) — the Report page's year filter, so the annual target genuinely resets each year
   instead of accumulating forever. Optional and defaults to no filtering, so the quarterly cron
   (which never passes it) keeps its existing all-time behavior unchanged. `category`, when given,
   likewise counts only courses in that training category (the Report page's Category filter). */
/* Same MPPL department names as index.html's MPPL_ONLY_DEPTS. */
const MPPL_ONLY_DEPTS = ["ENGINEERING", "HOUSEKEEPING", "PROPERTY MANAGEMENT", "PROTECTION MANAGEMENT"];
/* Report-only department label: an MPPL employee — or anyone in an MPPL department (e.g. a PLPL
   engineer), per explicit request — with MS/ORC set is reported under "MS - <DEPT>" / "ORC - <DEPT>"
   (e.g. "MS - ENGINEERING"), so MPPL departments split by MS/ORC. Everyone else (and anyone with
   no MS/ORC yet) keeps their plain department. */
function reportDeptOf(e) {
  var dept = e.dept || "";
  var isMppl = String(e.companyCode || "").trim().toUpperCase() === "MPPL";
  var isMpplDept = MPPL_ONLY_DEPTS.indexOf(dept.trim().toUpperCase()) !== -1;
  var msOrc = String(e.msOrc || "").trim().toUpperCase();
  return (isMppl || isMpplDept) && msOrc && dept ? msOrc + " - " + dept : dept;
}
/* Title-cases a report department label but keeps a leading "MS - " / "ORC - " in capitals. */
function reportDeptLabel(dept) {
  var m = String(dept || "").match(/^(MS|ORC) - (.*)$/);
  return m ? m[1] + " - " + titleCaseWords(m[2]) : titleCaseWords(dept);
}

async function computeReportForScope(scopedRows, year, category) {
  // KPI target / budget are those of the report's year (latest selected year if several).
  var targetYear = Array.isArray(year) ? (year.length ? Math.max.apply(null, year) : undefined) : year;
  var byEmail = {};
  scopedRows.forEach(function (e) {
    byEmail[e.email] = {
      yearTargetHours: targetHoursForEmployee(e, targetYear),
      yearBudget: occupationLimitsForEmployee(e, targetYear).budget,
      email: e.email,
      name: e.name || e.email,
      dept: reportDeptOf(e),
      companyCode: e.companyCode || "",
      jobCategory: e.jobCategory || "",
      hiredDate: e.hiredDate || "",
      completedCount: 0,
      completedHours: 0,
      upcomingCount: 0,
      pendingCount: 0,
      rejectedCount: 0,
      lastCompletedAt: null,
      // Total fee committed against the annual budget — every approved registration (registered
      // or completed), same "already-approved counts" scope as budgetUsedForEmployee/the
      // Overview page's budget card, not completed-only like completedHours above.
      actualCost: 0,
      // Same scope as actualCost but at the full course fee (fee_per_pax), ignoring any
      // "Course Fee after Funding" — the Department KPI Summary's pre-funding utilisation.
      preFundingCost: 0,
      // Hours of courses not yet completed: approved-but-upcoming + awaiting approval (same
      // scope as the Report's old "Pending" count, upcomingCount + pendingCount).
      pendingHours: 0,
    };
  });

  var emails = Object.keys(byEmail);
  /* registrations: one row per course each in-scope employee has ever registered for —
     collected from the same query already used for the aggregate counts above, so the
     Report page's per-employee "View Courses" drill-down and the combined CSV export can
     both work off data already fetched with this one call, no extra round trip per employee. */
  var registrations = [];
  if (emails.length > 0) {
    var params = [emails];
    var where = ``;
    // year / category may each be a single value or an array (Report page's multi-select filters).
    var yearList = Array.isArray(year) ? year : (year ? [year] : []);
    var categoryList = Array.isArray(category) ? category : (category ? [category] : []);
    if (yearList.length) { params.push(yearList); where += ` AND EXTRACT(YEAR FROM t.start_at AT TIME ZONE 'Asia/Singapore')::int = ANY($` + params.length + `::int[])`; }
    if (categoryList.length) { params.push(categoryList); where += ` AND t.training_category = ANY($` + params.length + `::text[])`; }
    var regRes = await pool.query(
      `SELECT r.id AS reg_id, r.employee_email, r.status, t.id, t.title, t.provider, t.training_category, t.start_at, t.end_at, t.day_times, t.hours_override, r.hours_override AS reg_hours_override, t.fee_per_pax, r.fee_after_funding,
              cert.file_name AS cert_file_name, cert.mime_type AS cert_mime_type, cert.uploaded_at AS cert_uploaded_at
       FROM etraining_registration r JOIN etraining_training t ON t.id = r.training_id
       LEFT JOIN etraining_certificate cert ON cert.registration_id = r.id
       WHERE lower(r.employee_email) = ANY($1::text[])` + where +
        ` ORDER BY t.start_at DESC`,
      params
    );
    var now = Date.now();
    regRes.rows.forEach(function (row) {
      var email = String(row.employee_email || "").toLowerCase();
      var bucket = byEmail[email];
      if (!bucket) return;
      var hours = computeTrainingHours(row, { hours_override: row.reg_hours_override });
      var isPastEnd = row.end_at && new Date(row.end_at).getTime() < now;
      var status;
      if (row.status === "approved") {
        bucket.actualCost += effectiveFee(row);
        bucket.preFundingCost += parseFloat(row.fee_per_pax) || 0;
      }
      if (row.status === "approved" && isPastEnd) {
        status = "completed";
        bucket.completedCount += 1;
        bucket.completedHours += hours;
        if (!bucket.lastCompletedAt || new Date(row.end_at) > new Date(bucket.lastCompletedAt)) {
          bucket.lastCompletedAt = row.end_at;
        }
      } else if (row.status === "approved") {
        status = "registered";
        bucket.upcomingCount += 1;
        bucket.pendingHours += hours;
      } else if (row.status === "pending") {
        status = "pending";
        bucket.pendingCount += 1;
        bucket.pendingHours += hours;
      } else if (row.status === "rejected") {
        status = "rejected";
        bucket.rejectedCount += 1;
      } else if (row.status === "withdrawn") {
        status = "withdrawn";
      }
      registrations.push({
        email: email,
        name: bucket.name,
        dept: bucket.dept,
        title: row.title,
        provider: row.provider || "",
        status: status,
        date: toDateStr(row.start_at),
        dateTo: toDateStr(row.end_at),
        hours: hours,
        // Full course fee, and the fee after HR-entered funding (= the full fee when none is set).
        feePreFunding: Math.round((parseFloat(row.fee_per_pax) || 0) * 100) / 100,
        feeAfterFunding: Math.round(effectiveFee(row) * 100) / 100,
        // Uploaded certificate (Report → employee courses: View / Download), null when none.
        registrationId: row.reg_id,
        certificate: row.cert_file_name ? { fileName: row.cert_file_name, mimeType: row.cert_mime_type, uploadedAt: toIsoMinute(row.cert_uploaded_at) } : null,
      });
    });
  }

  var employees = Object.keys(byEmail).map(function (k) {
    var b = byEmail[k];
    b.completedHours = Math.round(b.completedHours * 10) / 10;
    b.pendingHours = Math.round(b.pendingHours * 10) / 10;
    b.actualCost = Math.round(b.actualCost * 100) / 100;
    b.preFundingCost = Math.round(b.preFundingCost * 100) / 100;
    b.lastCompletedAt = b.lastCompletedAt ? toDateStr(b.lastCompletedAt) : "";
    return b;
  });

  return { employees: employees, registrations: registrations };
}

/* Report → "Registrations" sub page (HR only, user 2026-12-01): every registration with its course
   and approval details. Filtered by course start year(s) server-side (?year=2026,2025; default =
   current year) since migrated history is ~10k rows; every other filter is client-side. */
app.get("/api/report/registrations", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });
    var requester = await findEmployeeByEmail(user.email);
    if (!requester || roleForEmployee(requester) !== "hr") {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }
    var years = String(req.query.year || "").split(",").map(function (y) { return parseInt(y, 10); })
      .filter(function (y) { return y > 1990 && y < 2200; });
    if (!years.length) years = [sgtYear()];
    var result = await pool.query(
      `SELECT r.id AS reg_id, r.employee_email, r.status, r.created_at AS reg_created_at,
              r.hod_decision_by, r.hod_decision_at, r.hr_decision_by, r.hr_decision_at,
              r.awaiting_registration, r.registration_confirmed_by, r.registration_confirmed_at,
              r.rejection_reason, r.withdraw_remark, r.withdrawn_at, r.fee_after_funding, r.hours_override AS reg_hours_override,
              t.id AS training_id, t.title, t.category, t.training_category, t.course_format, t.provider, t.location,
              t.start_at, t.end_at, t.day_times, t.hours_override, t.fee_per_pax, t.initiated_by,
              (bl.id IS NOT NULL) AS has_bond,
              (cert.registration_id IS NOT NULL) AS has_certificate
       FROM etraining_registration r
       JOIN etraining_training t ON t.id = r.training_id
       LEFT JOIN etraining_bond_letter bl ON bl.registration_id = r.id
       LEFT JOIN etraining_certificate cert ON cert.registration_id = r.id
       WHERE EXTRACT(YEAR FROM t.start_at AT TIME ZONE 'Asia/Singapore')::int = ANY($1::int[])
       ORDER BY r.created_at DESC`,
      [years]
    );
    var dir = {};
    (await getEmployeeDirectory()).forEach(function (e) { dir[String(e.email || "").toLowerCase()] = e; });
    var now = Date.now();
    var rows = result.rows.map(function (r) {
      var email = String(r.employee_email || "").toLowerCase();
      var e = dir[email] || {};
      var status = r.status;
      if (status === "approved") status = r.end_at && new Date(r.end_at).getTime() < now ? "completed" : "registered";
      else if (status === "pending") status = r.awaiting_registration ? "pending_registration" : (r.hod_decision_at ? "pending_hr" : "pending_manager");
      else if (status === "withdrawn" && /^Removed by /.test(r.withdraw_remark || "")) status = "removed";
      return {
        id: r.reg_id, trainingId: r.training_id,
        name: e.name || r.employee_email, email: email,
        dept: e.dept ? reportDeptOf(e) : "", companyCode: e.companyCode || "",
        title: r.title, category: r.training_category || "", courseType: r.category || "Internal",
        format: r.course_format || "", provider: r.provider || "", location: r.location || "",
        date: toDateStr(r.start_at), dateTo: toDateStr(r.end_at),
        hours: computeTrainingHours(r, { hours_override: r.reg_hours_override }),
        fee: Number(r.fee_per_pax) || 0,
        feeAfterFunding: r.fee_after_funding === null || r.fee_after_funding === undefined ? null : Number(r.fee_after_funding),
        status: status,
        registeredAt: toIsoMinute(r.reg_created_at),
        managerBy: r.hod_decision_by || "", managerAt: toIsoMinute(r.hod_decision_at),
        hrBy: r.hr_decision_by || "", hrAt: toIsoMinute(r.hr_decision_at),
        regBy: r.registration_confirmed_by || "", regAt: toIsoMinute(r.registration_confirmed_at),
        remark: r.rejection_reason || r.withdraw_remark || "",
        bond: !!r.has_bond, certificate: !!r.has_certificate,
        initiatedBy: r.initiated_by || "",
      };
    });
    var yearRes = await pool.query(
      "SELECT DISTINCT EXTRACT(YEAR FROM start_at AT TIME ZONE 'Asia/Singapore')::int AS y FROM etraining_training WHERE start_at IS NOT NULL ORDER BY y DESC"
    );
    return res.json({ ok: true, years: years, allYears: yearRes.rows.map(function (x) { return x.y; }), rows: rows });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load registrations." });
  }
});

app.get("/api/report", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    if (!requester) return res.status(403).json({ ok: false, error: "Not authorized." });

    var role = roleForEmployee(requester);
    var isHr = role === "hr";
    if (!canViewReport(requester)) return res.status(403).json({ ok: false, error: "Not authorized." });

    var directoryRows = await getEmployeeDirectory();
    var scopedRows = reportScopeRows(directoryRows, requester);
    // ?year=YYYY from the Report page's year filter — absent/blank ("All Time") means no
    // filtering, same as before this existed.
    // ?year= is a comma-separated list (multi-select); an employee is in scope if eligible in any
    // selected year.
    var year = String(req.query.year || "").split(",").map(function (s) { return parseInt(s, 10); })
      .filter(function (n) { return Number.isFinite(n); });
    scopedRows = scopedRows.filter(function (e) {
      return year.length ? year.some(function (y) { return isReportEligibleForYear(e, y); }) : isReportEligibleForYear(e, sgtYear());
    });

    // ?category= from the Report page's Category filter — "|"-separated list (category names such as
    // "Health, Safety & Environment" contain commas); blank = every category.
    var category = String(req.query.category || "").split("|").map(function (s) { return s.trim(); }).filter(Boolean);

    var report = await computeReportForScope(scopedRows, year, category);

    return res.json({ ok: true, scope: isHr ? "hr" : (role === "admin" ? "admin" : "hod"), year: year, category: category, employees: report.employees, registrations: report.registrations });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load report." });
  }
});

/* HOD report sweep, every 2 months — triggered by the Cloud Scheduler job
   "plg-etraining-quarterly-hod-reports" (name kept from when it ran quarterly; now the 1st of
   Jan/Mar/May/Jul/Sep/Nov, 9am SGT). Emails every HOD (same
   definition roleForEmployee() uses: not HR-dept, and either has a direct report via mgr_email or
   has been explicitly set to "hod" via role_override) a two-sheet Summary+Courses workbook scoped
   to their full downline (collectDownline — same "team" scope the Report page itself uses), built
   with the exact same aggregation as GET /api/report (computeReportForScope) and the exact same
   workbook shape as the Report page's "Summary + Course Detail" export button
   (buildHodReportWorkbookBuffer). A HOD with an empty downline (e.g. a role_override'd HOD with no
   real reports yet) still gets an email, just with empty sheets — not worth special-casing. Same
   OIDC-bearer auth as the survey-reminders cron above (isAuthorizedCronRequest). Accepts an
   optional ?hodEmail= query param to run for a single HOD only (for testing/re-sends), instead of
   every HOD in the directory. */
app.post("/api/cron/quarterly-hod-reports", async function (req, res) {
  try {
    if (!(await isAuthorizedCronRequest(req))) {
      return res.status(403).json({ ok: false, error: "Forbidden" });
    }

    var directoryRows = await getEmployeeDirectory();

    var hodFilterEmail = String(req.query.hodEmail || "").trim().toLowerCase();
    var hodRows;
    if (hodFilterEmail) {
      hodRows = directoryRows.filter(function (e) { return e.email.toLowerCase() === hodFilterEmail; });
    } else {
      /* Computed in JS via roleForEmployee() (not a separate SQL rule) so this stays in lock-step
         with the same HR/HOD/User resolution used everywhere else — including an explicit
         role_override that overrides the dept-based HR check, which a hand-written SQL WHERE
         clause here could otherwise drift out of sync with. */
      var overrideRes = await pool.query(`SELECT email, role_override FROM etraining_employee_directory`);
      var overrideByEmail = {};
      overrideRes.rows.forEach(function (r) { overrideByEmail[r.email] = r.role_override || ""; });
      var byManagerEmail = {};
      // Active people only, on both sides: an Inactive HOD gets no report, and Inactive reports
      // don't make someone an HOD.
      var isActiveRow = function (e) { return String(e.status || "").toUpperCase().indexOf("INACTIVE") === -1; };
      directoryRows.forEach(function (e) { if (e.mgrEmail && isActiveRow(e)) byManagerEmail[e.mgrEmail] = true; });
      hodRows = directoryRows.filter(isActiveRow).filter(function (e) {
        var role = roleForEmployee({
          dept: e.dept,
          isManager: !!byManagerEmail[e.email],
          roleOverride: overrideByEmail[e.email] || "",
        });
        // An Admin who manages a team is still that team's HOD for the quarterly report.
        return role === "hod" || (role === "admin" && !!byManagerEmail[e.email]);
      });
    }

    var sent = 0;
    var results = [];
    for (var i = 0; i < hodRows.length; i++) {
      var hod = hodRows[i];
      try {
        // YTD for the year of the month just ended (the 1 Jan run covers the full previous year).
        var reportYearQ = sgtYear(Date.now() - 86400000);
        // Active team members only (same rule as the Report page).
        var scopedRows = collectDownline(directoryRows, hod.email.toLowerCase()).filter(function (e) {
          return isReportEligibleForYear(e, reportYearQ);
        });
        var report = await computeReportForScope(scopedRows, reportYearQ);
        var buffer = buildHodReportWorkbookBuffer(report.employees, report.registrations, reportYearQ);
        // Every department in this HOD's report (user 2026-12-01: list them all, comma separated).
        var reportDepts = [];
        report.employees.forEach(function (e) {
          var label = e.dept ? reportDeptLabel(e.dept) : "";
          if (label && reportDepts.indexOf(label) === -1) reportDepts.push(label);
        });
        reportDepts.sort();
        await sendHodReportEmail(hod, buffer, reportDepts);
        sent++;
        results.push({ hod: hod.email, teamSize: scopedRows.length, ok: true });
      } catch (err) {
        console.error("HOD report failed for " + hod.email + ":", err);
        results.push({ hod: hod.email, ok: false, error: err.message });
      }
    }

    return res.json({ ok: true, hodCount: hodRows.length, sent: sent, results: results });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to send HOD reports." });
  }
});

/* Employee List (HR only) — every active employee in etraining_employee_directory, with a computed
   role label (mirrors roleForEmployee()'s rule but done in one query across the whole table
   rather than per-row round trips). */
/* Distinct department names from the Employee List — any signed-in user (the Add Course modal's
   Provider dropdown for "Internal" courses). Names only, unlike HR-only /api/employees. */
app.get("/api/departments", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });
    var result = await pool.query(
      `SELECT DISTINCT upper(trim(dept)) AS dept FROM etraining_employee_directory
       WHERE dept IS NOT NULL AND trim(dept) <> '' ORDER BY 1`
    );
    return res.json({ ok: true, departments: result.rows.map(function (r) { return r.dept; }) });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load departments." });
  }
});

app.get("/api/employees", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    if (!requester || roleForEmployee(requester) !== "hr") {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }

    var result = await pool.query(
      `SELECT e.email, e.name, e.title, e.dept, e.mgr, e.mgr_email, e.status, e.role_override, e.company_code, e.hired_date, e.ms_orc, e.job_category, e.gender,
              EXISTS(SELECT 1 FROM etraining_employee_directory m WHERE m.mgr_email = e.email
                AND COALESCE(m.status, '') NOT ILIKE '%INACTIVE%') AS is_manager
       FROM etraining_employee_directory e
       ORDER BY e.name`
    );
    var employees = result.rows.map(function (r) {
      var role = roleForEmployee({ dept: r.dept, isManager: r.is_manager, roleOverride: r.role_override || "" });
      return {
        email: r.email, name: r.name, title: r.title, dept: r.dept, mgr: r.mgr, mgrEmail: r.mgr_email,
        status: r.status, roleOverride: r.role_override || "", companyCode: r.company_code || "", hiredDate: r.hired_date || "", msOrc: r.ms_orc || "", jobCategory: r.job_category || "", gender: r.gender || "", role: role,
      };
    });

    return res.json({ ok: true, employees: employees });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to load user list." });
  }
});

/* HR-triggered manual re-sync from the Sheet — the only other place besides the boot-time
   bootstrap below that calls syncEmployeesFromSheet()/talks to the Sheets API. Additive only:
   adds anyone new to the Sheet who isn't in the directory yet; never touches an existing row (use
   PUT /api/employees/:email below to fix an existing person's details). */
app.post("/api/employees/sync", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    if (!requester || roleForEmployee(requester) !== "hr") {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }

    var result = await syncEmployeesFromSheet();
    return res.json({ ok: true, added: result.added, statusUpdated: result.statusUpdated });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to sync from sheet." });
  }
});

/* Employee List "MS/ORC" — "MS" or "ORC"; anything else is stored as '' (not set). */
var MS_ORC_VALUES = ["MS", "ORC"];
function msOrcOf(b) {
  var v = String((b && b.msOrc) || "").trim().toUpperCase();
  return MS_ORC_VALUES.indexOf(v) !== -1 ? v : "";
}
/* Employee List "Occupation Code" (job_category) — free text, uppercased; the Edit User form
   offers the codes configured in Settings (occupationLimits). */
function jobCategoryOf(b) {
  return String((b && b.jobCategory) || "").trim().toUpperCase().slice(0, 40);
}
/* Employee List "Gender" — "Male" or "Female"; anything else is stored as '' (not set). Filled
   from HR's monthly Namelist (SEX column), then HR-editable. */
var GENDER_VALUES = ["Male", "Female"];
function genderOf(b) {
  var v = String((b && b.gender) || "").trim().toLowerCase();
  var match = GENDER_VALUES.filter(function (g) { return g.toLowerCase() === v; })[0];
  return match || "";
}

/* HR-only creation of a brand-new directory row — for someone not yet in the GlobalEmployeeList
   Sheet (e.g. a new hire ahead of the next sync, or a manager who needs HOD access without a real
   row of their own). Email is the primary key, so a duplicate is a 409, not a silent overwrite —
   use PUT below to edit an existing row instead. */
app.post("/api/employees", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    if (!requester || roleForEmployee(requester) !== "hr") {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }

    var b = req.body || {};
    var email = String(b.email || "").trim().toLowerCase();
    if (!email) return res.status(400).json({ ok: false, error: "Email is required." });

    var roleOverride = roleOverrideOf(b.roleOverride);
    // Same dd/mm/yyyy validation as PUT /api/employees/:email — see its comment.
    var hiredDate = /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(String(b.hiredDate || "").trim()) ? b.hiredDate.trim() : "";

    var result = await pool.query(
      `INSERT INTO etraining_employee_directory (email, name, title, dept, mgr, mgr_email, status, status_changed_at, role_override, company_code, hired_date, ms_orc, job_category, gender)
       VALUES ($1, $2, $3, $4, $5, $6, $7, CASE WHEN $7 ILIKE '%INACTIVE%' THEN now() ELSE NULL END, $8, $9, $10, $11, $12, $13)
       ON CONFLICT (email) DO NOTHING`,
      [email, b.name || "", b.title || "", b.dept || "", b.mgr || "", String(b.mgrEmail || "").toLowerCase(), b.status || "", roleOverride, b.companyCode || "", hiredDate, msOrcOf(b), jobCategoryOf(b), genderOf(b)]
    );

    if (result.rowCount === 0) return res.status(409).json({ ok: false, error: "A user with this email already exists." });

    return res.json({ ok: true, email: email });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to add user." });
  }
});

/* HR-only edit of an existing directory row's details — the table is now the editable source of
   truth for user configuration, so this (not the Sheet) is how a user's info gets corrected.
   Email is the primary key and isn't editable here (would just be a different row). */
app.put("/api/employees/:email", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    if (!requester || roleForEmployee(requester) !== "hr") {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }

    var b = req.body || {};
    var targetEmail = String(req.params.email || "").toLowerCase();
    var roleOverride = roleOverrideOf(b.roleOverride);
    // Same dd/mm/yyyy format as the Sheet-sourced value (see hired_date's migration comment /
    // index.html's ddMmYyyyToIsoDate) — malformed input is dropped rather than stored, since a
    // bad value would silently break the Report chart's hire-date exclusion parsing.
    var hiredDate = /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(String(b.hiredDate || "").trim()) ? b.hiredDate.trim() : "";
    var result = await pool.query(
      `UPDATE etraining_employee_directory
       SET name = $1, title = $2, dept = $3, mgr = $4, mgr_email = $5, status = $6,
           status_changed_at = CASE
             WHEN $6 ILIKE '%INACTIVE%' THEN
               CASE WHEN status IS DISTINCT FROM $6 THEN now() ELSE status_changed_at END
             ELSE NULL
           END,
           role_override = $7, company_code = $8, hired_date = $9,
           ms_orc = CASE WHEN $12::boolean THEN $11 ELSE ms_orc END,
           job_category = CASE WHEN $14::boolean THEN $13 ELSE job_category END,
           gender = CASE WHEN $16::boolean THEN $15 ELSE gender END
       WHERE email = $10`,
      [
        b.name || "",
        b.title || "",
        b.dept || "",
        b.mgr || "",
        String(b.mgrEmail || "").toLowerCase(),
        b.status || "",
        roleOverride,
        b.companyCode || "",
        hiredDate,
        targetEmail,
        msOrcOf(b),
        // Only touch ms_orc when the request carries it, so an older client never blanks it.
        Object.prototype.hasOwnProperty.call(b, "msOrc"),
        jobCategoryOf(b),
        Object.prototype.hasOwnProperty.call(b, "jobCategory"),
        genderOf(b),
        Object.prototype.hasOwnProperty.call(b, "gender"),
      ]
    );

    if (result.rowCount === 0) return res.status(404).json({ ok: false, error: "User not found." });

    return res.json({ ok: true });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to update user." });
  }
});

/* HR-only permanent removal of a directory row (e.g. someone who's left) — does not touch any
   course/registration/report data, only their own row in etraining_employee_directory. Anyone
   still pointing at this email as their mgr_email keeps that stale reference; not cleaned up
   here, matching the app's existing "no cascading integrity" style elsewhere. */
app.delete("/api/employees/:email", async function (req, res) {
  try {
    var user = await getRequestUser(req);
    if (!user) return res.status(400).json({ ok: false, error: "Missing X-User-Email header" });

    var requester = await findEmployeeByEmail(user.email);
    if (!requester || roleForEmployee(requester) !== "hr") {
      return res.status(403).json({ ok: false, error: "Not authorized." });
    }

    var targetEmail = String(req.params.email || "").toLowerCase();
    var result = await pool.query(`DELETE FROM etraining_employee_directory WHERE email = $1`, [targetEmail]);
    if (result.rowCount === 0) return res.status(404).json({ ok: false, error: "User not found." });

    return res.json({ ok: true });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ ok: false, error: "Failed to remove user." });
  }
});

/* One-time, idempotent schema bump for the new subject-matter Category field (Leadership,
   Technical, Compliance, etc.) — distinct from the existing `category` column, which actually
   stores Course Type (Internal/External) despite its name. Runs on every boot; IF NOT EXISTS
   makes re-running harmless once the column is already there. */
pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS training_category TEXT DEFAULT ''")
  .catch(function (err) { console.error("Schema migration failed (training_category):", err); })
  /* Snapshot of the creator's department at course-creation time — backs the Overview page's
     "created by my department" sort/highlight. New courses get this written at creation time
     (POST /api/courses); existing pre-migration rows only ever had created_by (a plain name
     string, no email) to go on, backfilled below by matching that name against the directory. */
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS created_by_dept TEXT DEFAULT ''"); })
  .catch(function (err) { console.error("Schema migration failed (created_by_dept):", err); })
  /* One-time-ish backfill for rows created before created_by_dept existed — matches created_by
     (a name, not an email) case-insensitively against etraining_employee_directory.name. Runs
     every boot but only ever touches rows still blank, so it's harmless to repeat; a created_by
     that doesn't match any current directory name (typo, someone since removed, a duplicate name)
     just stays blank, same as before this backfill existed. */
  .then(function () {
    return pool.query(
      `UPDATE etraining_training t
       SET created_by_dept = d.dept
       FROM etraining_employee_directory d
       WHERE COALESCE(t.created_by_dept, '') = ''
         AND COALESCE(t.created_by, '') <> ''
         AND lower(d.name) = lower(t.created_by)`
    );
  })
  .catch(function (err) { console.error("Schema migration failed (backfill created_by_dept):", err); })
  /* Backs the "Created" field on course detail for courses with no registration row (open
     "Company" courses, or /api/library's view of anything) — mapCourse() now falls back to this
     when there's no reg.created_at to use instead. DEFAULT now() means existing rows get the
     migration's run time rather than their true original creation time, which is a reasonable
     one-time backfill given there's no other record of it. */
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS created_at TIMESTAMPTZ DEFAULT now()"); })
  .catch(function (err) { console.error("Schema migration failed (created_at):", err); })
  /* Training bond letters now live in their own table (etraining_bond_letter, below) instead of
     as columns on etraining_registration — drops the short-lived bond_signature/bond_signed_at
     columns from the first version of this feature. Data loss is fine here: only a couple of
     disposable test rows ever used them. */
  .then(function () { return pool.query("ALTER TABLE etraining_registration DROP COLUMN IF EXISTS bond_signature"); })
  .catch(function (err) { console.error("Schema migration failed (drop bond_signature):", err); })
  .then(function () { return pool.query("ALTER TABLE etraining_registration DROP COLUMN IF EXISTS bond_signed_at"); })
  .catch(function (err) { console.error("Schema migration failed (drop bond_signed_at):", err); })
  /* One signed bond letter per registration (UNIQUE registration_id) — the whole generated PDF
     (agreement text + employee/course details + drawn signature), stored as base64. Only ever
     created for a personal course with fee >= $1,200 (see POST /api/courses). */
  .then(function () {
    return pool.query(
      `CREATE TABLE IF NOT EXISTS etraining_bond_letter (
        id TEXT PRIMARY KEY,
        registration_id TEXT UNIQUE NOT NULL,
        training_id TEXT NOT NULL,
        employee_email TEXT NOT NULL,
        signature_pdf TEXT NOT NULL,
        signed_at TIMESTAMPTZ DEFAULT now()
      )`
    );
  })
  .catch(function (err) { console.error("Schema migration failed (etraining_bond_letter):", err); })
  /* One completion certificate per registration (JPG or PDF), uploaded by the registrant once the
     course is completed; re-uploading replaces it. */
  .then(function () {
    return pool.query(
      `CREATE TABLE IF NOT EXISTS etraining_certificate (
        registration_id TEXT PRIMARY KEY,
        training_id TEXT NOT NULL,
        employee_email TEXT NOT NULL,
        file_name TEXT NOT NULL,
        mime_type TEXT NOT NULL,
        data BYTEA NOT NULL,
        uploaded_at TIMESTAMPTZ DEFAULT now()
      )`
    );
  })
  .catch(function (err) { console.error("Schema migration failed (etraining_certificate):", err); })
  /* Feedback files (Excel/PDF) HR uploads against a course — e.g. a provider's evaluation results
     or paper forms — shown alongside the online responses in Course Feedback Results. */
  .then(function () {
    return pool.query(
      `CREATE TABLE IF NOT EXISTS etraining_feedback_file (
        id TEXT PRIMARY KEY,
        training_id TEXT NOT NULL,
        file_name TEXT NOT NULL,
        mime_type TEXT NOT NULL,
        data BYTEA NOT NULL,
        uploaded_by TEXT NOT NULL,
        uploaded_at TIMESTAMPTZ DEFAULT now()
      )`
    );
  })
  .then(function () { return pool.query("CREATE INDEX IF NOT EXISTS etraining_feedback_file_training_idx ON etraining_feedback_file (training_id)"); })
  .catch(function (err) { console.error("Schema migration failed (etraining_feedback_file):", err); })
  /* One survey response per registration (UNIQUE registration_id, upserted on resubmit) — only
     fillable once a course is actually completed (approved + end_at in the past), and only by
     the registrant themselves. */
  .then(function () {
    return pool.query(
      `CREATE TABLE IF NOT EXISTS etraining_survey (
        id TEXT PRIMARY KEY,
        registration_id TEXT UNIQUE NOT NULL,
        training_id TEXT NOT NULL,
        employee_email TEXT NOT NULL,
        rating INT NOT NULL,
        recommend BOOLEAN,
        liked_most TEXT,
        improvements TEXT,
        created_at TIMESTAMPTZ DEFAULT now(),
        updated_at TIMESTAMPTZ DEFAULT now()
      )`
    );
  })
  .catch(function (err) { console.error("Schema migration failed (etraining_survey):", err); })
  /* HR-editable per-course feedback form: answers + the form as it was when
     submitted. rating stops being required — new responses leave the old columns NULL. */
  .then(function () { return pool.query("ALTER TABLE etraining_survey ADD COLUMN IF NOT EXISTS answers JSONB"); })
  .then(function () { return pool.query("ALTER TABLE etraining_survey ADD COLUMN IF NOT EXISTS form_snapshot JSONB"); })
  .then(function () { return pool.query("ALTER TABLE etraining_survey ALTER COLUMN rating DROP NOT NULL"); })
  .catch(function (err) { console.error("Schema migration failed (etraining_survey answers):", err); })
  // Google Calendar event id of a Company course on the PLG Learning calendar (see syncCompanyCourseToCalendar).
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS gcal_event_id TEXT"); })
  .catch(function (err) { console.error("Schema migration failed (gcal_event_id):", err); })
  // Per-course feedback form (NULL = the standard FEEDBACK_FORM_DEFAULT).
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS feedback_form JSONB"); })
  .catch(function (err) { console.error("Schema migration failed (feedback_form):", err); })
  // HR-written Course Objectives / Follow-Up Actions for the Feedback Summary evaluation table.
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS feedback_objectives TEXT"); })
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS feedback_followup TEXT"); })
  .catch(function (err) { console.error("Schema migration failed (feedback summary notes):", err); })
  /* Creates etraining_employee_directory (per-column ADD COLUMN IF NOT EXISTS so this is safe to
     run against a table that already exists from a prior boot) and, if it's currently empty,
     bootstraps it with one full sync from the Sheet — the only time this happens automatically;
     every later re-sync is the HR-triggered POST /api/employees/sync above. Blocking app.listen()
     on this is deliberate: no request should be servable before findEmployeeByEmail() has
     something to read, and this only runs long (a few hundred sequential upserts) on the very
     first boot after this deploy, since every later boot finds the table non-empty and skips
     straight through. */
  .then(function () {
    return pool.query("CREATE TABLE IF NOT EXISTS etraining_employee_directory (email TEXT PRIMARY KEY)")
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS name TEXT"); })
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS title TEXT"); })
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS dept TEXT"); })
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS mgr TEXT"); })
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS mgr_email TEXT"); })
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS status TEXT"); })
      /* HR-settable "User"/"HOD" override — see roleForEmployee()'s comment for why this exists
         and how it interacts with the automatic is-manager-via-mgr_email rule. Empty string means
         no override (the original automatic behavior). */
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS role_override TEXT DEFAULT ''"); })
      /* HR-settable Company Code — not part of the GlobalEmployeeList Sheet, so it's DB-only and
         edited the same way as role_override (via the Add/Edit User modal), never synced. */
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS company_code TEXT DEFAULT ''"); })
      // Employee List "MS/ORC" (msOrcOf()); '' = not set yet. HR-entered only, never from the Sheet.
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS ms_orc TEXT DEFAULT ''"); })
      /* Sourced from the Sheet's "HiredDate" column (see fetchEmployeeSheetRows/
         syncEmployeesFromSheet) — plain TEXT, not DATE, since it's just displayed on the User
         List as-is (whatever format the Sheet's column shows), never computed on. */
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS hired_date TEXT DEFAULT ''"); })
      // Sheet's employeeDisplayName — avatar initials only, not shown in the Employee List.
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS display_name TEXT DEFAULT ''"); })
      // Employee List "Occupation Code" = Sheet's jobCategory (DIR/SVP/AM/EXEC/...) — picks the
      // per-code training budget and bond letter amount (SETTINGS.occupationLimits).
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS job_category TEXT DEFAULT ''"); })
      // Employee List "Gender" (genderOf()); '' = not set. From HR's Namelist, then HR-edited.
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS gender TEXT DEFAULT ''"); })
      /* Tracks when `status` last became an Inactive value — used by GET /api/report to keep
         showing someone through the calendar year they went inactive, then drop them the year
         after. Cleared back to NULL whenever status is edited back to an Active value (see
         POST/PUT /api/employees). Can't know the real historical date for anyone already
         Inactive before this column existed, so backfilled to "today" as a starting point. */
      .then(function () { return pool.query("ALTER TABLE etraining_employee_directory ADD COLUMN IF NOT EXISTS status_changed_at TIMESTAMPTZ"); })
      .then(function () { return pool.query("UPDATE etraining_employee_directory SET status_changed_at = now() WHERE status ILIKE '%INACTIVE%' AND status_changed_at IS NULL"); })
      .then(function () { return pool.query("SELECT COUNT(*)::int AS n FROM etraining_employee_directory"); })
      .then(function (countRes) {
        if (countRes.rows[0].n === 0) {
          console.log("etraining_employee_directory is empty — bootstrapping from the Sheet...");
          return syncEmployeesFromSheet().then(function (result) {
            console.log("Bootstrapped etraining_employee_directory with " + result.added + " employees.");
          });
        }
      });
  })
  .catch(function (err) { console.error("Schema migration failed (etraining_employee_directory):", err); })
  /* Tracks when the last survey-feedback reminder email was sent for a registration, so the daily
     cron sweep above can tell "never sent, and course ended 1+ day ago" apart from "already sent,
     wait for its deadline (survey_deadline_at, below) to pass before re-sending." NULL until the
     first reminder goes out. */
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS survey_reminder_sent_at TIMESTAMPTZ"); })
  .catch(function (err) { console.error("Schema migration failed (survey_reminder_sent_at):", err); })
  /* Set to survey_reminder_sent_at + 2 days every time a reminder is (re-)sent — shown in the
     reminder email itself ("Deadline" row). NULL until the first reminder goes out (same as
     survey_reminder_sent_at). */
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS survey_deadline_at TIMESTAMPTZ"); })
  .catch(function (err) { console.error("Schema migration failed (survey_deadline_at):", err); })
  /* How many survey reminders a registration has had — the sweep stops at 3. Registrations already
     reminded before this column existed (sent_at set, count still 0) count as 1 reminder sent. */
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS survey_reminder_count INTEGER NOT NULL DEFAULT 0"); })
  .then(function () { return pool.query("UPDATE etraining_registration SET survey_reminder_count = 1 WHERE survey_reminder_sent_at IS NOT NULL AND survey_reminder_count = 0"); })
  .catch(function (err) { console.error("Schema migration failed (survey_reminder_count):", err); })
  /* Required whenever a manager or HR rejects a registration — see the reason prompt added to the
     Reject flow in index.html and the rejection email, which now shows it under a "Reason" row. */
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS rejection_reason TEXT"); })
  .catch(function (err) { console.error("Schema migration failed (rejection_reason):", err); })
  // Required remark entered when an employee withdraws; shown in the manager's withdrawal email.
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS withdraw_remark TEXT"); })
  .catch(function (err) { console.error("Schema migration failed (withdraw_remark):", err); })
  // Status the registration had when withdrawn ('pending'/'approved') + when — lets /api/approvals
  // show a request withdrawn mid-approval to its approver as "Withdrawn by Registrant".
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS withdrawn_from_status TEXT, ADD COLUMN IF NOT EXISTS withdrawn_at TIMESTAMPTZ"); })
  .catch(function (err) { console.error("Schema migration failed (withdrawn_from_status):", err); })
  // Creator's email (created_by only holds their name) — gates DELETE /api/courses/:trainingId.
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS created_by_email TEXT"); })
  .catch(function (err) { console.error("Schema migration failed (created_by_email):", err); })
  // Frozen hours targets/budgets per past year — see settingsForYear().
  .then(function () { return pool.query("CREATE TABLE IF NOT EXISTS etraining_target_history (year INT PRIMARY KEY, value JSONB NOT NULL, saved_by TEXT, saved_at TIMESTAMPTZ DEFAULT now())"); })
  .catch(function (err) { console.error("Schema migration failed (etraining_target_history):", err); })
  // HR-entered "Course Fee after Funding"; NULL = not set, budget/cost falls back to fee_per_pax.
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS fee_after_funding NUMERIC"); })
  .catch(function (err) { console.error("Schema migration failed (fee_after_funding):", err); })
  /* HR's "Feedback is mandatory" tick on Company courses HR added: true / false; NULL for every other
     course (follows course type) — see isFeedbackRequired. First added as NOT NULL DEFAULT false, so
     relax that, and set NULL on every course that isn't an HR-added Company course. Company courses
     (initiated_by 'HR') are also added by Dept Admins — those go NULL too (creator not HR). Only
     touches rows still false, so HR's explicit ticks/unticks on its own courses are kept. */
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS feedback_mandatory BOOLEAN"); })
  .then(function () { return pool.query("ALTER TABLE etraining_training ALTER COLUMN feedback_mandatory DROP NOT NULL, ALTER COLUMN feedback_mandatory DROP DEFAULT"); })
  .then(function () { return pool.query("UPDATE etraining_training SET feedback_mandatory = NULL WHERE feedback_mandatory = false AND COALESCE(initiated_by, '') <> 'HR'"); })
  .then(async function () {
    var rows = (await pool.query("SELECT id, created_by_email FROM etraining_training WHERE feedback_mandatory = false AND initiated_by = 'HR'")).rows;
    for (var i = 0; i < rows.length; i++) {
      var creator = rows[i].created_by_email ? await findEmployeeByEmail(rows[i].created_by_email).catch(function () { return null; }) : null;
      if (!creator || roleForEmployee(creator) !== "hr") {
        await pool.query("UPDATE etraining_training SET feedback_mandatory = NULL WHERE id = $1", [rows[i].id]);
      }
    }
  })
  .catch(function (err) { console.error("Schema migration failed (feedback_mandatory):", err); })
  /* Fee after funding moved from the course to each registration (per employee). One-time move:
     copy any course-level value onto that course's registrations that don't have their own yet,
     then clear the course-level value so it's never applied again (no-op on later boots). */
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS fee_after_funding NUMERIC"); })
  .then(function () {
    return pool.query(
      `UPDATE etraining_registration r SET fee_after_funding = t.fee_after_funding
       FROM etraining_training t
       WHERE t.id = r.training_id AND t.fee_after_funding IS NOT NULL AND r.fee_after_funding IS NULL`
    );
  })
  .then(function () { return pool.query("UPDATE etraining_training SET fee_after_funding = NULL WHERE fee_after_funding IS NOT NULL"); })
  .catch(function (err) { console.error("Schema migration failed (registration fee_after_funding):", err); })
  /* MOM mandatory courses: the attendee's certificate expires cert_validity_years after the course
     ends; etraining_mom_reminder records which HR reminder ('2m' / '1m' before expiry) has been
     sent per registration so the daily cron never sends one twice. */
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS mom_mandatory BOOLEAN DEFAULT false"); })
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS cert_validity_years INT"); })
  .then(function () {
    return pool.query(
      `CREATE TABLE IF NOT EXISTS etraining_mom_reminder (
        registration_id TEXT NOT NULL,
        stage TEXT NOT NULL,
        sent_at TIMESTAMPTZ DEFAULT now(),
        PRIMARY KEY (registration_id, stage)
      )`
    );
  })
  .catch(function (err) { console.error("Schema migration failed (mom_mandatory):", err); })
  // Last certificate-upload reminder sent to the employee (MOM courses); NULL = never.
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS cert_upload_reminder_sent_at TIMESTAMPTZ"); })
  .catch(function (err) { console.error("Schema migration failed (cert_upload_reminder_sent_at):", err); })
  /* 'immediate' (default, unchanged behavior) sends sendManagerPendingApprovalEmail right away on
     submission. 'daily_recap' skips that immediate email — set from the Add Course modal's new
     "include in manager's daily recap" checkbox — and instead gets picked up by the
     /api/cron/manager-daily-recap sweep below, so a manager with many employees submitting at
     once gets one digest email instead of being spammed one-per-registration. */
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS notify_mode TEXT NOT NULL DEFAULT 'immediate'"); })
  .catch(function (err) { console.error("Schema migration failed (notify_mode):", err); })
  // Last pending-approval reminder sent to the manager/HOD; NULL = never.
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS hod_reminder_sent_at TIMESTAMPTZ"); })
  .catch(function (err) { console.error("Schema migration failed (hod_reminder_sent_at):", err); })
  // Course-day reminders sent to the attendee: stage '5wd' (5 working days before) / '1d' (day before).
  .then(function () {
    return pool.query(
      `CREATE TABLE IF NOT EXISTS etraining_course_reminder (
        registration_id TEXT NOT NULL,
        stage TEXT NOT NULL,
        sent_at TIMESTAMPTZ DEFAULT now(),
        PRIMARY KEY (registration_id, stage)
      )`
    );
  })
  .catch(function (err) { console.error("Schema migration failed (etraining_course_reminder):", err); })
  // Add Course "Course Format" (COURSE_FORMATS); '' = not set (courses created before the field).
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS course_format TEXT NOT NULL DEFAULT ''"); })
  .catch(function (err) { console.error("Schema migration failed (course_format):", err); })
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS location TEXT NOT NULL DEFAULT ''"); })
  .catch(function (err) { console.error("Schema migration failed (location):", err); })
  // External courses: after the approval(s), HR confirms the actual registration (user 2026-12-01).
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS awaiting_registration BOOLEAN NOT NULL DEFAULT false, ADD COLUMN IF NOT EXISTS registration_confirmed_by TEXT, ADD COLUMN IF NOT EXISTS registration_confirmed_at TIMESTAMPTZ"); })
  .catch(function (err) { console.error("Schema migration failed (awaiting_registration):", err); })
  // 2026-11-05: "Training Course" and "Workshop" merged into one "Training Course/Workshop" format.
  .then(function () {
    return pool.query(`UPDATE etraining_training SET course_format = CASE
        WHEN course_format IN ('Online - Training Course', 'Online - Workshop') THEN 'Online - Training Course/Workshop'
        ELSE 'On-site - Training Course/Workshop' END
      WHERE course_format IN ('Online - Training Course', 'Online - Workshop', 'On-site - Training Course', 'On-site - Workshop')`)
      .then(function (r) { if (r.rowCount) console.log("Course format merge: updated " + r.rowCount + " course(s)"); });
  })
  .catch(function (err) { console.error("Course format merge failed:", err); })
  // Per-day times for multi-day courses whose days differ (see courseRange()); NULL = same every day.
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS day_times JSONB"); })
  // Old-system hours for migrated courses (see computeTrainingHours); NULL = calculate from the schedule.
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS hours_override NUMERIC"); })
  .then(function () { return pool.query("ALTER TABLE etraining_registration ADD COLUMN IF NOT EXISTS hours_override NUMERIC"); })
  .catch(function (err) { console.error("Schema migration failed (day_times):", err); })
  /* Course-level default for the SAME "Recap the approval in batch" toggle, now also offered on
     the "Company" audience in the Add Course modal — a "Company" course has no auto-registration
     of its own to carry a notify_mode (see POST /api/courses), but many *different* employees can
     register for it over time via POST /api/courses/:trainingId/register (or for anyone else's
     "internal" personal course, discoverable the same way — see Available Courses). Each new
     registration against this training inherits this default instead of always defaulting to
     'immediate', so a popular open course doesn't spam its approver one email per registrant
     either. */
  .then(function () { return pool.query("ALTER TABLE etraining_training ADD COLUMN IF NOT EXISTS default_notify_mode TEXT NOT NULL DEFAULT 'immediate'"); })
  .catch(function (err) { console.error("Schema migration failed (default_notify_mode):", err); })
  /* HR Settings page storage — one row per SETTINGS key; see SETTINGS_DEFAULTS. Loaded before
     app.listen() so the first request already sees HR's saved values, not the defaults. */
  .then(function () {
    return pool.query(
      `CREATE TABLE IF NOT EXISTS etraining_settings (
         key TEXT PRIMARY KEY,
         value JSONB,
         updated_by TEXT,
         updated_at TIMESTAMPTZ DEFAULT now()
       )`
    );
  })
  /* One-time switch to the 2026 course category list: only replaces a saved list that is still
     exactly the old default, so any later HR edit in Settings → Training Categories is kept. */
  .then(function () {
    return pool.query("SELECT value FROM etraining_settings WHERE key = 'trainingCategories'").then(function (r) {
      var saved = r.rows[0] && r.rows[0].value;
      if (Array.isArray(saved) && JSON.stringify(saved) === JSON.stringify(TRAINING_CATEGORIES_OLD)) {
        return pool.query(
          "UPDATE etraining_settings SET value = $1::jsonb, updated_by = 'system', updated_at = now() WHERE key = 'trainingCategories'",
          [JSON.stringify(TRAINING_CATEGORIES_2026)]
        ).then(function () { console.log("trainingCategories switched to the 2026 list."); });
      }
    });
  })
  .catch(function (err) { console.error("trainingCategories migration failed:", err); })
  .then(function () { return loadSettings(); })
  .catch(function (err) { console.error("Settings load failed (using defaults):", err); })
  .then(function () {
    app.listen(PORT, function () {
      console.log("plg-e-training listening on " + PORT);
    });
    // Not awaited — a Sheets hiccup here must never block or crash the server.
    backfillDisplayNamesFromSheet()
      .then(function (n) { if (n) console.log("Backfilled display_name for " + n + " employees."); })
      .catch(function (err) { console.error("display_name backfill failed:", err); })
      .then(function () { return backfillJobCategoriesFromSheet(); })
      .then(function (n) { if (n) console.log("Backfilled job_category for " + n + " employees."); })
      .catch(function (err) { console.error("job_category backfill failed:", err); });
  });
