/**
 * Question Bank Pro v4.2 — Multi-Sheet Backend (MCQ, Poly_MCQ, CQ)
 * Fast Batching, Copy-Friendly Columns (ID at end), Default Pass: admin123
 */
const QBP = {
  VERSION: "5.2.0",
  DEFAULT_PASS: "admin123",
  QUESTION_SHEETS: ["MCQ", "Poly_MCQ", "CQ", "Short_Question", "Broad_Question", "Image_Question"],
  HEADERS: {
    Classes: ["id", "name", "level", "group", "order", "createdAt", "updatedAt"],
    Subjects: ["id", "name", "code", "classId", "language", "createdAt", "updatedAt"],
    Chapters: ["id", "name", "subjectId", "classId", "number", "createdAt", "updatedAt"],
    Topics: ["id", "name", "chapterId", "createdAt", "updatedAt"],

    // প্রশ্ন, উত্তর, নম্বর, মান, বোর্ড, সাল, অধ্যায়, ট্যাগ আগে; ID সবার শেষে
    MCQ: [
      "Class", "Subject", "Chapter", "Topic", "Question",
      "Option A", "Option B", "Option C", "Option D", "Right Answer",
      "Marks", "Difficulty", "Board", "Year", "Source", "Language", "Tags",
      "Explanation", "Image URL", "Favourite", "Active", "ID"
    ],
    Poly_MCQ: [
      "Class", "Subject", "Chapter", "Topic", "Question",
      "Statement i", "Statement ii", "Statement iii", "Footer",
      "Option A", "Option B", "Option C", "Option D", "Right Answer",
      "Marks", "Difficulty", "Board", "Year", "Source", "Language", "Tags",
      "Explanation", "Image URL", "Favourite", "Active", "ID"
    ],
    CQ: [
      "Class", "Subject", "Chapter", "Topic", "Main Question",
      "Sub Question A", "Sub Question B", "Sub Question C", "Sub Question D",
      "Marks", "Difficulty", "Board", "Year", "Source", "Language", "Tags",
      "Explanation", "Image URL", "Favourite", "Active", "ID"
    ],
    Short_Question: [
      "Class", "Subject", "Chapter", "Topic", "Question", "Right Answer",
      "Marks", "Difficulty", "Board", "Year", "Source", "Language", "Tags",
      "Explanation", "Image URL", "Favourite", "Active", "ID"
    ],
    Broad_Question: [
      "Class", "Subject", "Chapter", "Topic", "Question", "Right Answer",
      "Marks", "Difficulty", "Board", "Year", "Source", "Language", "Tags",
      "Explanation", "Image URL", "Favourite", "Active", "ID"
    ],
    Image_Question: [
      "Class", "Subject", "Chapter", "Topic", "Question", "Right Answer",
      "Image URL", "Image Caption", "Marks", "Difficulty", "Board", "Year",
      "Source", "Language", "Tags", "Explanation", "Favourite", "Active", "ID"
    ],

    // লিগ্যাসি Questions শিটও পড়া হবে যাতে পুরনো কোনো প্রশ্ন হারিয়ে না যায়
    Questions: [
      "id", "text", "type", "subjectId", "classId", "chapterId", "topicId",
      "language", "marks", "difficulty", "sourceType", "board", "institution",
      "year", "tags", "options", "subQuestions", "explanation", "imageUrl",
      "imageCaption", "imageAlign", "imageWidth", "favourite", "active",
      "createdAt", "updatedAt"
    ],

    Boards: ["id", "name", "code", "createdAt", "updatedAt"],
    QuestionSources: ["id", "name", "category", "createdAt", "updatedAt"],
    QuestionPapers: [
      "id", "title", "institution", "subjectId", "classId", "examName",
      "examYear", "time", "fullMarks", "layout", "paperSize", "orientation",
      "instructions", "createdAt"
    ],
    PaperQuestions: ["id", "paperId", "questionId", "section", "order", "marks"],
    Settings: ["key", "value", "updatedAt"],
    UploadLogs: ["id", "fileName", "questionType", "totalRows", "imported", "failed", "duplicates", "errors", "createdAt"],
    AdminLogs: ["id", "event", "status", "time"]
  }
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.payload) {
    return output_(p.callback, { ok: true, success: true, app: "Question Bank Pro", version: QBP.VERSION });
  }
  try {
    const req = JSON.parse(p.payload);
    return output_(p.callback, route_(req));
  } catch (err) {
    return output_(p.callback, { ok: false, success: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  try {
    let raw = "";
    if (e && e.postData && e.postData.contents) {
      raw = e.postData.contents;
    } else if (e && e.parameter && e.parameter.payload) {
      raw = e.parameter.payload;
    }
    const body = raw ? JSON.parse(raw) : {};
    const res = route_(body);
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, success: false, error: String(err.message || err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function output_(cb, obj) {
  const body = JSON.stringify(obj).replace(/</g, "\\u003c");
  if (!/^[A-Za-z_$][\w$.]*$/.test(cb || "")) {
    return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(cb + "(" + body + ");")
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function route_(r) {
  if (!r || !r.action) throw new Error("Missing action parameter.");
  if (!["bootstrap", "verifyAdmin", "getDeveloperCV"].includes(r.action)) {
    const secret = getAdminPassword_();
    if (!secret || !r.token || CacheService.getScriptCache().get("auth_" + r.token) !== secret) throw new Error("Admin login required");
  }
  switch (r.action) {
    case "bootstrap": return bootstrapResponse_(r);
    case "getDeveloperCV": { const row=sheet_("Settings").getDataRange().getValues().find(x=>x[0]==="developer_cv"); return {ok:true,profile:row?JSON.parse(row[1]):{}}; }
    case "saveDeveloperCV": { const profile=r.profile||{}; const allowed=["name","role","photo","address","about","education","experience","skills","projects","achievements","certifications","email","phone","facebook","github","linkedin","website","youtube","animation","contact"]; const clean={}; allowed.forEach(k=>{if(typeof profile[k]==="string")clean[k]=profile[k].slice(0,6000);else if(typeof profile[k]==="boolean")clean[k]=profile[k];}); if(!clean.contact){delete clean.email;delete clean.phone;delete clean.address;} const value=JSON.stringify(clean); if(value.length>45000)throw new Error("CV too long"); const lock=LockService.getScriptLock();lock.waitLock(10000);try{const sh=sheet_("Settings"),i=sh.getDataRange().getValues().findIndex(x=>x[0]==="developer_cv");if(i>=0)sh.getRange(i+1,2,1,2).setValues([[value,new Date()]]);else sh.appendRow(["developer_cv",value,new Date()]);}finally{lock.releaseLock();}return {ok:true}; }

    case "verifyAdmin": return verifyAdmin_(r.password);
    case "setAdminPass": { if (String(r.password || "").length < 8) throw new Error("Minimum 8 characters"); const sh=sheet_("Settings"); const rows=sh.getDataRange().getValues(); const i=rows.findIndex(x=>x[0]==="admin_password"); if(i>=0) sh.getRange(i+1,2).setValue(r.password); else sh.appendRow(["admin_password",r.password,new Date()]); return {ok:true}; }
    case "setupDatabase":
    case "migrateDatabase": return { ok: true, success: true, message: migrateDatabase() };
    case "backupDatabase": return backupDatabase_();
    case "restoreDatabase": return restoreDatabase_(r.backupData);
    case "saveAcademic": return saveAcademic_(r.entity, r.id, r.data || {});
    case "deleteAcademic": return deleteAcademic_(r.entity, r.id);
    case "saveQuestion":
    case "addQuestion": return saveQuestion_(r.id, r.data || r.question || {});
    case "bulkUpdateQuestions": return bulkUpdateQuestions_(r.ids || [], r.updates || {});
    case "bulkDeleteQuestions": return bulkDeleteQuestions_(r.ids || []);
    case "deleteQuestion": return deleteQuestionById_(r.id);
    case "toggleFavourite": return toggleFavouriteById_(r.id);
    case "bulkImport":
    case "bulkImportQuestions": return bulkImport_(r.rows || r.questions || [], r.meta || {});
    case "savePaper": return savePaper_(r);
    case "deletePaper": return deleteRow_("QuestionPapers", r.id);
    case "saveAdminLog": return saveAdminLog_(r.log || {});
    case "imageStart": return imageStart_(r);
    case "imageChunk": return imageChunk_(r);
    case "imageFinish": return imageFinish_(r);
    default: throw new Error("Unknown action: " + r.action);
  }
}

function getAdminPassword_() {
  try {
    const sh = sheet_("Settings");
    const v = sh.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]) === "admin_password" && String(v[i][1] || "").trim()) {
        return String(v[i][1]).trim();
      }
    }
  } catch (_) {}
  return "";
}

function verifyAdmin_(password) {
  const secret = getAdminPassword_();
  const ok = !!secret && String(password || "").trim() === secret;
  const token = ok ? Utilities.getUuid() + Utilities.getUuid() : "";
  if (ok) CacheService.getScriptCache().put("auth_" + token, getAdminPassword_(), 21600);
  return { ok: true, success: true, authenticated: ok, token };
}

function saveAdminLog_(log) {
  const sh = sheet_("AdminLogs");
  sh.appendRow([
    log.id || Utilities.getUuid(),
    log.event || "Admin Login",
    log.status || "Success",
    log.time || new Date().toLocaleString("bn-BD")
  ]);
  return { ok: true, success: true };
}

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty("QBP_SHEET_ID");
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (_) {}
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Run setupDatabase() from a spreadsheet-bound script.");
  PropertiesService.getScriptProperties().setProperty("QBP_SHEET_ID", ss.getId());
  return ss;
}

function ensureSheetWithHeaders_(ss, name) {
  const targetHeaders = QBP.HEADERS[name];
  if (!targetHeaders) throw new Error("Unknown sheet: " + name);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, targetHeaders.length).setValues([targetHeaders]);
    styleHeader_(sh, targetHeaders.length);
    return sh;
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, targetHeaders.length).setValues([targetHeaders]);
    styleHeader_(sh, targetHeaders.length);
  } else {
    const currentHeaders = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    const missing = targetHeaders.filter(h => !currentHeaders.includes(h));
    if (missing.length > 0) {
      const startCol = currentHeaders.length + 1;
      sh.getRange(1, startCol, 1, missing.length).setValues([missing]);
      styleHeader_(sh, currentHeaders.length + missing.length);
    }
  }
  return sh;
}

function sheet_(n) {
  const ss = ss_();
  let sh = ss.getSheetByName(n);
  if (!sh) {
    if (n === "QuestionPapers" && ss.getSheetByName("PaperHistory")) return ss.getSheetByName("PaperHistory");
    if (n === "PaperQuestions" && ss.getSheetByName("PaperItems")) return ss.getSheetByName("PaperItems");
    if (QBP.HEADERS[n]) {
      return ensureSheetWithHeaders_(ss, n);
    }
    throw new Error("Missing sheet " + n + ". Run setupDatabase() or migrateDatabase().");
  }
  return sh;
}

function setupDatabase() { return migrateDatabase(); }

function migrateDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || ss_();
  if (!ss) throw new Error("Open Apps Script from the target Google Sheet.");
  PropertiesService.getScriptProperties().setProperty("QBP_SHEET_ID", ss.getId());

  Object.keys(QBP.HEADERS).forEach(name => {
    if (name === "Questions") return; // লিগ্যাসি শিট থাকলে জোর করে খালি ট্যাব বানাবো না যদি না থাকে
    ensureSheetWithHeaders_(ss, name);
  });
  if (ss.getSheetByName("Questions")) {
    ensureSheetWithHeaders_(ss, "Questions");
  }

  seedDefaults_();
  const folder = DriveApp.getFoldersByName("QuestionBankPro_Images");
  if (!folder.hasNext()) DriveApp.createFolder("QuestionBankPro_Images");
  return "Database v4.2 ready (MCQ, Poly_MCQ, CQ sheets active): " + ss.getUrl();
}

function styleHeader_(sh, colCount) {
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, colCount).setBackground("#0f172a").setFontColor("#ffffff").setFontWeight("bold");
}

function seedDefaults_() {
  const settings = sheet_("Settings");
  const rows = settings.getDataRange().getValues();
  const idx = rows.findIndex(r => r[0] === "admin_password");
  if (idx < 0) settings.appendRow(["admin_password", "admin123", new Date()]);
  else if (!String(rows[idx][1] || "").trim()) settings.getRange(idx+1,2).setValue("admin123");
  const boardsSh = sheet_("Boards");
  if (boardsSh.getLastRow() <= 1) {
    const now = new Date().toISOString();
    ["Dhaka", "Chattogram", "Rajshahi", "Cumilla", "Jashore", "Sylhet", "Barishal", "Dinajpur", "Mymensingh", "Madrasah", "Technical"]
      .forEach(b => boardsSh.appendRow([Utilities.getUuid(), b, b.slice(0, 3).toUpperCase(), now, now]));
  }
  const srcSh = sheet_("QuestionSources");
  if (srcSh.getLastRow() <= 1) {
    const now = new Date().toISOString();
    ["Own Questions", "Board Questions", "School Questions", "College Questions", "Model Test Questions", "Admission Questions"]
      .forEach(s => srcSh.appendRow([Utilities.getUuid(), s, s, now, now]));
  }
}

function createSpreadsheetSnapshot_(ss, prefix) {
  const stamp = Utilities.formatDate(new Date(), "Asia/Dhaka", "yyyyMMdd_HHmmss");
  return ss.copy(ss.getName() + "_" + prefix + "_" + stamp).getUrl();
}

function list_(n) {
  let sh;
  try { sh = sheet_(n); } catch (e) { return []; }
  const v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  const h = v.shift().map(String);
  return v.filter(r => r.some(cell => cell !== "" && cell != null)).map(r => {
    const o = {};
    h.forEach((k, i) => {
      let x = r[i];
      if ((k === "options" || k === "subQuestions") && typeof x === "string") {
        try { x = x ? JSON.parse(x) : []; } catch (_) { x = []; }
      }
      if (k === "favourite" || k === "active" || k === "Favourite" || k === "Active") {
        x = x === true || String(x).toLowerCase() === "true";
      }
      o[k] = x instanceof Date ? x.toISOString() : x;
    });
    return o;
  });
}

function targetSheetForQuestion_(type, isPoly) {
  const t = normalizeType_(type);
  if (t === "MCQ") return isPoly ? "Poly_MCQ" : "MCQ";
  if (t === "CQ") return "CQ";
  if (t === "Short Question") return "Short_Question";
  if (t === "Broad Question") return "Broad_Question";
  if (t === "Image-based Question") return "Image_Question";
  return "MCQ";
}

function isPolyText_(text) {
  const s = String(text || "");
  return /\bi\.\s/i.test(s) && /\bii\.\s/i.test(s);
}

function parseRightAnswerIndex_(ansVal) {
  const raw = String(ansVal ?? "").trim().toUpperCase();
  if (!raw) return -1;
  if (raw === "A" || raw === "ক" || raw === "1" || raw === "১") return 0;
  if (raw === "B" || raw === "খ" || raw === "2" || raw === "২") return 1;
  if (raw === "C" || raw === "গ" || raw === "3" || raw === "৩") return 2;
  if (raw === "D" || raw === "ঘ" || raw === "4" || raw === "৪") return 3;
  return -1;
}

function formatRightAnswerLetter_(options) {
  if (!Array.isArray(options) || !options.length) return "";
  const idx = options.findIndex(o => Boolean(o.correct));
  if (idx < 0) return "";
  const useIdx = idx;
  return ["A", "B", "C", "D"][useIdx] || "A";
}

function readAllQuestionsNormalized_(classes, subjects, chapters, topics) {
  const clsById = new Map(classes.map(c => [String(c.id), c]));
  const subById = new Map(subjects.map(s => [String(s.id), s]));
  const chapById = new Map(chapters.map(ch => [String(ch.id), ch]));
  const topById = new Map(topics.map(tp => [String(tp.id), tp]));

  const clsByName = new Map(classes.map(c => [String(c.name).trim().toLowerCase(), c]));
  const subByName = new Map(subjects.map(s => [String(s.name).trim().toLowerCase(), s]));
  const chapByName = new Map(chapters.map(ch => [`${String(ch.name).trim().toLowerCase()}|${String(ch.subjectId)}`, ch]));
  const chapByNameOnly = new Map(chapters.map(ch => [String(ch.name).trim().toLowerCase(), ch]));
  const topByName = new Map(topics.map(tp => [String(tp.name).trim().toLowerCase(), tp]));

  const all = [];

  QBP.QUESTION_SHEETS.forEach(shName => {
    const sh = ss_().getSheetByName(shName);
    if (!sh || sh.getLastRow() < 2) return;
    const vals = sh.getDataRange().getValues();
    const h = vals[0].map(String);

    for (let rIdx = 1; rIdx < vals.length; rIdx++) {
      const row = vals[rIdx];
      if (!row.some(cell => cell !== "" && cell != null)) continue;

      const rec = {};
      h.forEach((col, cIdx) => {
        rec[col] = row[cIdx] instanceof Date ? row[cIdx].toISOString() : row[cIdx];
      });

      const clsObj = academicFromRow_(classes, "Classes", rec.Class, rec.classId, {});
      const subObj = academicFromRow_(subjects, "Subjects", rec.Subject, rec.subjectId, {classId: clsObj?.id || ""});
      const chapObj = academicFromRow_(chapters, "Chapters", rec.Chapter, rec.chapterId, {subjectId: subObj?.id || "", classId: clsObj?.id || ""});
      const topObj = academicFromRow_(topics, "Topics", rec.Topic, rec.topicId, {chapterId: chapObj?.id || ""});

      let qText = String(rec.Question || rec["Main Question"] || rec.text || "").trim();
      if (shName === "Poly_MCQ") {
        const s1 = String(rec["Statement i"] || "").trim();
        const s2 = String(rec["Statement ii"] || "").trim();
        const s3 = String(rec["Statement iii"] || "").trim();
        const footer = String(rec.Footer || "").trim();
        const polyPart = [
          s1 ? `i. ${s1}` : "",
          s2 ? `ii. ${s2}` : "",
          s3 ? `iii. ${s3}` : "",
          footer
        ].filter(Boolean).join("\n");
        if (polyPart && !qText.includes("i. ")) {
          qText = qText ? `${qText}\n${polyPart}` : polyPart;
        }
      }
      if (!qText) continue;

      const isCqSheet = shName === "CQ";
      const type = isCqSheet
        ? "CQ"
        : (shName === "Short_Question" ? "Short Question"
          : (shName === "Broad_Question" ? "Broad Question"
            : (shName === "Image_Question" ? "Image-based Question" : "MCQ")));

      let options = [];
      if (type === "MCQ") {
        const rightIdx = parseRightAnswerIndex_(rec["Right Answer"]);
        const rawOpts = ["Option A", "Option B", "Option C", "Option D"]
          .map((k, idx) => ({ text: String(rec[k] ?? "").trim(), correct: idx === rightIdx }))
          .filter(o => o.text !== "");
        if (rawOpts.length) options = rawOpts;
      }

      let subQuestions = [];
      if (type === "CQ") {
        const labels = ["ক", "খ", "গ", "ঘ"];
        subQuestions = ["Sub Question A", "Sub Question B", "Sub Question C", "Sub Question D"]
          .map((k, idx) => ({ label: labels[idx], text: String(rec[k] ?? "").trim(), marks: idx + 1 }))
          .filter(sq => sq.text !== "");
      }

      const rowId = String(rec.ID || rec.id || `${shName}_row_${rIdx + 1}`).trim();
      const favVal = rec.Favourite === true || rec.favourite === true || String(rec.Favourite || rec.favourite || "").toLowerCase() === "true";

      all.push({
        id: rowId,
        _sheetName: shName,
        _rowIndex: rIdx + 1,
        text: qText,
        type,
        isPoly: shName === "Poly_MCQ" || isPolyText_(qText),
        classId: clsObj ? String(clsObj.id) : "",
        subjectId: subObj ? String(subObj.id) : "",
        chapterId: chapObj ? String(chapObj.id) : "",
        topicId: topObj ? String(topObj.id) : "",
        marks: Number(rec.Marks || rec.marks) || (type === "CQ" ? 10 : type === "Broad Question" ? 5 : type === "Short Question" ? 2 : 1),
        difficulty: String(rec.Difficulty || rec.difficulty || "Medium").trim() || "Medium",
        board: String(rec.Board || rec.board || "").trim(),
        year: String(rec.Year || rec.year || "").trim(),
        sourceType: String(rec.Source || rec.sourceType || "Own Questions").trim() || "Own Questions",
        language: String(rec.Language || rec.language || "Bangla").trim() || "Bangla",
        tags: String(rec.Tags || rec.tags || "").trim(),
        explanation: String(rec.Explanation || rec.explanation || "").trim(),
        imageUrl: String(rec["Image URL"] || rec.imageUrl || "").trim(),
        imageCaption: String(rec["Image Caption"] || rec.imageCaption || "").trim(),
        imageAlign: "center",
        imageWidth: "100%",
        options,
        subQuestions,
        favourite: favVal,
        active: String(rec.Active).toLowerCase() !== "false"
      });
    }
  });

  // পুরনো Questions শিটে কোনো ডেটা থাকলে সেটিও যুক্ত করা
  const legacySh = ss_().getSheetByName("Questions");
  if (legacySh && legacySh.getLastRow() > 1) {
    const legacyList = list_("Questions");
    legacyList.forEach(q => {
      if (!q.text) return;
      let opts = q.options;
      if (typeof opts === "string") {
        try { opts = JSON.parse(opts); } catch (_) { opts = []; }
      }
      let subs = q.subQuestions;
      if (typeof subs === "string") {
        try { subs = JSON.parse(subs); } catch (_) { subs = []; }
      }
      all.push({
        ...q,
        _sheetName: "Questions",
        options: Array.isArray(opts) ? opts : [],
        subQuestions: Array.isArray(subs) ? subs : []
      });
    });
  }

  return all;
}

function bootstrap_() {
  const classes = list_("Classes");
  const subjects = list_("Subjects");
  const chapters = list_("Chapters");
  const topics = list_("Topics");
  const questions = readAllQuestionsNormalized_(classes, subjects, chapters, topics);

  return {
    ok: true,
    success: true,
    version: QBP.VERSION,
    data: {
      classes,
      subjects,
      chapters,
      topics,
      questions,
      boards: list_("Boards"),
      sources: list_("QuestionSources"),
      papers: list_("QuestionPapers"),
      uploadLogs: list_("UploadLogs").slice(-30).reverse(),
      adminLoginLogs: []
    }
  };
}

function buildQuestionRowObject_(qData, classes, subjects, chapters, topics, sheetName, existingId) {
  const clsName = classes.find(c => String(c.id) === String(qData.classId))?.name || qData.class || qData.Class || "";
  const subName = subjects.find(s => String(s.id) === String(qData.subjectId))?.name || qData.subject || qData.Subject || "";
  const chapName = chapters.find(ch => String(ch.id) === String(qData.chapterId))?.name || qData.chapter || qData.Chapter || "";
  const topName = topics.find(tp => String(tp.id) === String(qData.topicId))?.name || qData.topic || qData.Topic || "";

  const opts = Array.isArray(qData.options) ? qData.options : [];
  const subs = Array.isArray(qData.subQuestions) ? qData.subQuestions : [];
  const rightAns = qData.rightAnswer || formatRightAnswerLetter_(opts);

  let mainQ = String(qData.text || qData.question || "").trim();
  let s1 = "", s2 = "", s3 = "", footer = "";

  if (sheetName === "Poly_MCQ") {
    const lines = mainQ.split(/\r?\n/);
    const kept = [];
    lines.forEach(line => {
      const t = line.trim();
      if (/^i\.\s+/i.test(t) && !s1) s1 = t.replace(/^i\.\s+/i, "").trim();
      else if (/^ii\.\s+/i.test(t) && !s2) s2 = t.replace(/^ii\.\s+/i, "").trim();
      else if (/^iii\.\s+/i.test(t) && !s3) s3 = t.replace(/^iii\.\s+/i, "").trim();
      else if (/নিচের কোনটি সঠিক|which one is correct/i.test(t) && !footer) footer = t;
      else kept.push(line);
    });
    mainQ = kept.join("\n").trim();
    if (!footer) footer = "নিচের কোনটি সঠিক?";
  }

  return {
    Class: clsName,
    Subject: subName,
    Chapter: chapName,
    Topic: topName,
    Question: mainQ,
    "Main Question": mainQ,
    "Statement i": s1,
    "Statement ii": s2,
    "Statement iii": s3,
    Footer: footer,
    "Option A": opts[0]?.text || "",
    "Option B": opts[1]?.text || "",
    "Option C": opts[2]?.text || "",
    "Option D": opts[3]?.text || "",
    "Right Answer": rightAns,
    "Sub Question A": subs[0]?.text || "",
    "Sub Question B": subs[1]?.text || "",
    "Sub Question C": subs[2]?.text || "",
    "Sub Question D": subs[3]?.text || "",
    Marks: Number(qData.marks) || (sheetName === "CQ" ? 10 : 1),
    Difficulty: qData.difficulty || "Medium",
    Board: qData.board || "",
    Year: qData.year || "",
    Source: qData.sourceType || "Own Questions",
    Language: qData.language || "Bangla",
    Tags: qData.tags || "",
    Explanation: qData.explanation || "",
    "Image URL": qData.imageUrl || "",
    "Image Caption": qData.imageCaption || "",
    Favourite: Boolean(qData.favourite),
    Active: qData.active !== false,
    ID: existingId || Utilities.getUuid()
  };
}

function saveQuestion_(id, d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const qType = normalizeType_(d.type);
    const isPoly = Boolean(d.isPoly) || (qType === "MCQ" && isPolyText_(d.text));
    const shName = targetSheetForQuestion_(qType, isPoly);
    const sh = ensureSheetWithHeaders_(ss_(), shName);

    const [classes, subjects, chapters, topics] = academicLists_();

    if (!String(d.text || "").trim()) throw new Error("Question text is required.");
    if (!d.subjectId && !d.subject && !d.Subject) throw new Error("Select a subject.");
    if (qType === "MCQ" && (!Array.isArray(d.options) || d.options.length < 2)) {
      throw new Error("MCQ requires at least two options.");
    }

    const vals = sh.getDataRange().getValues();
    const h = vals[0].map(String);
    const idCol = h.indexOf("ID");
    let foundRow = -1;
    let existingId = id || "";

    if (id) {
      for (let i = 1; i < vals.length; i++) {
        const cellId = idCol > -1 ? String(vals[i][idCol]) : "";
        if (cellId === String(id) || `${shName}_row_${i + 1}` === String(id)) {
          foundRow = i + 1;
          existingId = cellId || `${shName}_row_${i + 1}`;
          break;
        }
      }
    }

    const obj = buildQuestionRowObject_(d, classes, subjects, chapters, topics, shName, existingId);
    const rowArr = h.map(col => (obj[col] !== undefined ? obj[col] : ""));

    if (foundRow > 0) {
      sh.getRange(foundRow, 1, 1, h.length).setValues([rowArr]);
    } else {
      sh.appendRow(rowArr);
    }
    return { ok: true, success: true, id: obj.ID };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function findQuestionLocationById_(id) {
  const target = String(id || "");
  if (!target) return null;
  for (let s = 0; s < QBP.QUESTION_SHEETS.length; s++) {
    const shName = QBP.QUESTION_SHEETS[s];
    const sh = ss_().getSheetByName(shName);
    if (!sh || sh.getLastRow() < 2) continue;
    const vals = sh.getDataRange().getValues();
    const h = vals[0].map(String);
    const idCol = h.indexOf("ID");
    for (let r = 1; r < vals.length; r++) {
      const cid = idCol > -1 ? String(vals[r][idCol]) : "";
      if (cid === target || `${shName}_row_${r + 1}` === target) {
        return { sh, shName, rowIndex: r + 1, headers: h, rowValues: vals[r] };
      }
    }
  }
  const leg = ss_().getSheetByName("Questions");
  if (leg && leg.getLastRow() > 1) {
    const vals = leg.getDataRange().getValues();
    for (let r = 1; r < vals.length; r++) {
      if (String(vals[r][0]) === target) {
        return { sh: leg, shName: "Questions", rowIndex: r + 1, headers: vals[0].map(String), rowValues: vals[r] };
      }
    }
  }
  return null;
}

function toggleFavouriteById_(id) {
  const loc = findQuestionLocationById_(id);
  if (!loc) throw new Error("Question not found.");
  const favCol = loc.headers.indexOf("Favourite") > -1 ? loc.headers.indexOf("Favourite") : loc.headers.indexOf("favourite");
  if (favCol > -1) {
    const cur = loc.rowValues[favCol] === true || String(loc.rowValues[favCol]).toLowerCase() === "true";
    loc.sh.getRange(loc.rowIndex, favCol + 1).setValue(!cur);
  }
  return { ok: true, success: true };
}

function deleteQuestionById_(id) {
  const loc = findQuestionLocationById_(id);
  if (!loc) throw new Error("Record not found.");
  loc.sh.deleteRow(loc.rowIndex);
  return { ok: true, success: true };
}

function bulkUpdateQuestions_(ids, updates) {
  if (!ids.length) throw new Error("No questions selected.");
  const idSet = new Set(ids.map(String));
  const chapters = list_("Chapters");
  const chapName = updates.chapterId ? (chapters.find(c => String(c.id) === String(updates.chapterId))?.name || "") : "";
  let updated = 0;

  QBP.QUESTION_SHEETS.forEach(shName => {
    const sh = ss_().getSheetByName(shName);
    if (!sh || sh.getLastRow() < 2) return;
    const vals = sh.getDataRange().getValues();
    const h = vals[0].map(String);
    const idCol = h.indexOf("ID");
    const chapCol = h.indexOf("Chapter");
    const diffCol = h.indexOf("Difficulty");
    let changed = false;

    for (let r = 1; r < vals.length; r++) {
      const rid = idCol > -1 ? String(vals[r][idCol]) : `${shName}_row_${r + 1}`;
      if (idSet.has(rid)) {
        if (chapName && chapCol > -1) { vals[r][chapCol] = chapName; changed = true; }
        if (updates.difficulty && diffCol > -1) { vals[r][diffCol] = updates.difficulty; changed = true; }
        updated++;
      }
    }
    if (changed) {
      sh.getRange(2, 1, vals.length - 1, h.length).setValues(vals.slice(1));
    }
  });

  return { ok: true, success: true, updated };
}

function bulkDeleteQuestions_(ids) {
  if (!ids.length) throw new Error("No questions selected.");
  const idSet = new Set(ids.map(String));
  let deleted = 0;

  QBP.QUESTION_SHEETS.forEach(shName => {
    const sh = ss_().getSheetByName(shName);
    if (!sh || sh.getLastRow() < 2) return;
    const vals = sh.getDataRange().getValues();
    const h = vals[0].map(String);
    const idCol = h.indexOf("ID");
    for (let r = vals.length - 1; r >= 1; r--) {
      const rid = idCol > -1 ? String(vals[r][idCol]) : `${shName}_row_${r + 1}`;
      if (idSet.has(rid)) {
        sh.deleteRow(r + 1);
        deleted++;
      }
    }
  });

  return { ok: true, success: true, deleted };
}

/**
 * FAST MULTI-SHEET BULK IMPORT (MCQ, Poly_MCQ, CQ)
 */
function bulkImport_(rows, meta) {
  if (!Array.isArray(rows) || !rows.length) throw new Error("No rows received.");
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const ss = ss_();
    const [classes, subjects, chapters, topics] = academicLists_();

    // বিদ্যমান প্রশ্নগুলোর সিগনেচার দ্রুত সেটে রাখা
    const existingQs = readAllQuestionsNormalized_(classes, subjects, chapters, topics);
    const existingSignatures = new Set(
      existingQs.map(q => `${String(q.type)}|${String(q.subjectId)}|${String(q.chapterId)}|${String(q.text).trim().toLowerCase()}|${q.board}|${q.year}`)
    );

    // প্রতিটি টার্গেট শিটের ব্যাচ অ্যারে প্রস্তুত রাখা
    const batchBySheet = {};
    const headersBySheet = {};

    let ok = 0, failed = 0, duplicates = 0;
    const errors = [];

    rows.forEach((r, i) => {
      const rowNum = (meta.offset || 0) + i + 2;
      try {
        const qType = normalizeType_(r.type || meta.defaultType || "MCQ");
        let qText = String(r.text || r.question || r.mainQuestion || r.Question || "").trim();
        const s1 = String(r["Statement i"] || r.stmt1 || "").trim();
        const s2 = String(r["Statement ii"] || r.stmt2 || "").trim();
        const s3 = String(r["Statement iii"] || r.stmt3 || "").trim();
        const footer = String(r.Footer || r.footer || "").trim();

        const isPoly = Boolean(r.isPoly) || Boolean(s1 || s2 || s3) || (qType === "MCQ" && isPolyText_(qText));
        if (!qText && (s1 || s2 || s3)) {
          qText = [s1 ? `i. ${s1}` : "", s2 ? `ii. ${s2}` : "", s3 ? `iii. ${s3}` : "", footer].filter(Boolean).join("\n");
        }
        if (!qText) throw new Error("Question text is empty.");

        const rawClass = r.class || r.Class || "";
        const rawSubj = r.subject || r.Subject || "";
        const rawChap = r.chapter || r.Chapter || "";
        const rawTop = r.topic || r.Topic || "";

        const cls = findOrCreateAcademic_(classes, "Classes", rawClass, { level: "", group: "", order: classes.length + 1 });
        const subj = findOrCreateAcademic_(subjects, "Subjects", rawSubj, {
          code: String(rawSubj || "").slice(0, 4).toUpperCase(),
          classId: cls ? cls.id : "",
          language: r.language || r.Language || "Both"
        });
        if (!subj) throw new Error("Subject is required.");

        const chap = findOrCreateChapter_(chapters, rawChap, subj.id, cls ? cls.id : "");
        const top = rawTop && chap ? findOrCreateTopic_(topics, rawTop, chap.id) : null;

        const sig = `${qType}|${subj.id}|${chap ? chap.id : ""}|${qText.toLowerCase()}|${String(r.board || r.Board || "").trim()}|${String(r.year || r.Year || "").trim()}`;
        if (existingSignatures.has(sig)) {
          duplicates++;
          return;
        }
        existingSignatures.add(sig);

        const shName = targetSheetForQuestion_(qType, isPoly);
        if (!headersBySheet[shName]) {
          const sh = ensureSheetWithHeaders_(ss, shName);
          headersBySheet[shName] = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
          batchBySheet[shName] = [];
        }

        let parsedOptions = r.options || [];
        if (typeof parsedOptions === "string") {
          try { parsedOptions = JSON.parse(parsedOptions); } catch (_) { parsedOptions = []; }
        }
        let parsedSubQ = r.subQuestions || [];
        if (typeof parsedSubQ === "string") {
          try { parsedSubQ = JSON.parse(parsedSubQ); } catch (_) { parsedSubQ = []; }
        }

        // মূল প্রশ্ন অংশ (বহুপদী হলে মূল স্টেম আলাদা রাখা)
        let stemOnly = qText;
        let p1 = s1, p2 = s2, p3 = s3, pFooter = footer;
        if (shName === "Poly_MCQ" && (!p1 && !p2 && !p3)) {
          const lines = qText.split(/\r?\n/);
          const kept = [];
          lines.forEach(line => {
            const t = line.trim();
            if (/^i\.\s+/i.test(t) && !p1) p1 = t.replace(/^i\.\s+/i, "").trim();
            else if (/^ii\.\s+/i.test(t) && !p2) p2 = t.replace(/^ii\.\s+/i, "").trim();
            else if (/^iii\.\s+/i.test(t) && !p3) p3 = t.replace(/^iii\.\s+/i, "").trim();
            else if (/নিচের কোনটি সঠিক|which one is correct/i.test(t) && !pFooter) pFooter = t;
            else kept.push(line);
          });
          stemOnly = kept.join("\n").trim();
          if (!pFooter) pFooter = "নিচের কোনটি সঠিক?";
        }

        const rightAns = r.rightAnswer || r["Correct Answer"] || r["Right Answer"] || formatRightAnswerLetter_(parsedOptions);
        const rowMap = {
          Class: cls ? cls.name : String(rawClass).trim(),
          Subject: subj.name,
          Chapter: chap ? chap.name : String(rawChap).trim(),
          Topic: top ? top.name : String(rawTop).trim(),
          Question: stemOnly,
          "Main Question": stemOnly,
          "Statement i": p1,
          "Statement ii": p2,
          "Statement iii": p3,
          Footer: pFooter,
          "Option A": parsedOptions[0]?.text || r["Option A"] || "",
          "Option B": parsedOptions[1]?.text || r["Option B"] || "",
          "Option C": parsedOptions[2]?.text || r["Option C"] || "",
          "Option D": parsedOptions[3]?.text || r["Option D"] || "",
          "Right Answer": rightAns,
          "Sub Question A": parsedSubQ[0]?.text || r["Sub Question A"] || "",
          "Sub Question B": parsedSubQ[1]?.text || r["Sub Question B"] || "",
          "Sub Question C": parsedSubQ[2]?.text || r["Sub Question C"] || "",
          "Sub Question D": parsedSubQ[3]?.text || r["Sub Question D"] || "",
          Marks: Number(r.marks || r.Marks) || (qType === "CQ" ? 10 : qType === "Broad Question" ? 5 : qType === "Short Question" ? 2 : 1),
          Difficulty: String(r.difficulty || r.Difficulty || "Medium").trim() || "Medium",
          Board: String(r.board || r.Board || "").trim(),
          Year: String(r.year || r.Year || "").trim(),
          Source: String(r.sourceType || r.source || r.Source || "Own Questions").trim() || "Own Questions",
          Language: String(r.language || r.Language || "Bangla").trim() || "Bangla",
          Tags: String(r.tags || r.Tags || (shName === "Poly_MCQ" ? "poly, mcq" : "")).trim(),
          Explanation: String(r.explanation || r.Explanation || "").trim(),
          "Image URL": String(r.imageUrl || r["Image URL"] || "").trim(),
          "Image Caption": String(r.imageCaption || r["Image Caption"] || "").trim(),
          Favourite: false,
          Active: true,
          ID: Utilities.getUuid()
        };

        const h = headersBySheet[shName];
        batchBySheet[shName].push(h.map(col => (rowMap[col] !== undefined ? rowMap[col] : "")));
        ok++;
      } catch (e) {
        failed++;
        errors.push(`Row ${rowNum}: ${e.message}`);
      }
    });

    // প্রতিটি শিটে একবারে setValues করে দ্রুত লেখা
    Object.keys(batchBySheet).forEach(shName => {
      const newRows = batchBySheet[shName];
      if (newRows.length > 0) {
        const sh = ensureSheetWithHeaders_(ss, shName);
        const h = headersBySheet[shName];
        sh.getRange(sh.getLastRow() + 1, 1, newRows.length, h.length).setValues(newRows);
      }
    });

    if (meta.isLastBatch !== false) {
      try {
        sheet_("UploadLogs").appendRow([
          Utilities.getUuid(),
          meta.fileName || "Excel_Import.xlsx",
          meta.defaultType || "Mixed",
          meta.totalRows || rows.length,
          (meta.prevImported || 0) + ok,
          (meta.prevFailed || 0) + failed,
          (meta.prevDuplicates || 0) + duplicates,
          errors.slice(0, 15).join(" | "),
          new Date().toISOString()
        ]);
      } catch (_) {}
    }

    return { ok: true, success: true, imported: ok, failed, duplicates, errors: errors.slice(0, 25) };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function write_(n, id, data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_(n);
    const lastCol = Math.max(sh.getLastColumn(), QBP.HEADERS[n].length);
    const h = sh.getLastRow() > 0 ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String).filter(Boolean) : QBP.HEADERS[n];
    const vals = sh.getDataRange().getValues();
    let ix = -1;
    for (let i = 1; i < vals.length; i++) if (String(vals[i][0]) === String(id)) { ix = i + 1; break; }
    const old = ix > 0 ? vals[ix - 1] : [];
    const now = new Date().toISOString();
    const rid = id || Utilities.getUuid();
    const row = h.map((k, i) => {
      if (k === "id") return rid;
      if (k === "createdAt") return old[i] || now;
      if (k === "updatedAt") return now;
      if (Object.prototype.hasOwnProperty.call(data, k)) {
        const val = data[k];
        return typeof val === "object" && val !== null ? JSON.stringify(val) : val;
      }
      return old[i] !== undefined ? old[i] : "";
    });
    if (ix > 0) sh.getRange(ix, 1, 1, h.length).setValues([row]);
    else sh.appendRow(row);
    return { ok: true, success: true, id: rid };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function saveAcademic_(entity, id, d) {
  const map = {
    subjects: ["Subjects", ["name", "code", "classId", "language"]],
    classes: ["Classes", ["name", "level", "group", "order"]],
    chapters: ["Chapters", ["name", "subjectId", "classId", "number"]],
    topics: ["Topics", ["name", "chapterId"]],
    boards: ["Boards", ["name", "code"]],
    sources: ["QuestionSources", ["name", "category"]]
  };
  const m = map[entity];
  if (!m) throw new Error("Invalid academic entity: " + entity);
  const data = {};
  m[1].forEach(k => (data[k] = String(d[k] ?? "").trim()));
  if (!data.name) throw new Error("Name is required.");
  if (entity === "chapters" && !data.subjectId) throw new Error("Select a subject.");
  if (entity === "topics" && !data.chapterId) throw new Error("Select a chapter.");
  return write_(m[0], id, data);
}

function deleteAcademic_(entity, id) {
  const map = { subjects: "Subjects", classes: "Classes", chapters: "Chapters", topics: "Topics", boards: "Boards", sources: "QuestionSources" };
  if (!map[entity]) throw new Error("Invalid entity.");
  const same = (a,b) => String(a) === String(b);
  const [classes,subjects,chapters,topics] = academicLists_();
  const field = {classes:"classId",subjects:"subjectId",chapters:"chapterId",topics:"topicId"}[entity];
  if (entity === "classes" && subjects.some(x=>same(x.classId,id))) throw new Error("Move its subjects first.");
  if (entity === "subjects" && chapters.some(x=>same(x.subjectId,id))) throw new Error("Move its chapters first.");
  if (entity === "chapters" && topics.some(x=>same(x.chapterId,id))) throw new Error("Move its topics first.");
  const questions = readAllQuestionsNormalized_(classes,subjects,chapters,topics);
  if (field && questions.some(x=>same(x[field],id))) throw new Error("This item has questions. Move them first.");
  if (entity === "boards") { const board=list_("Boards").find(x=>same(x.id,id)); if(board && questions.some(x=>same(x.board,board.name))) throw new Error("Board is used by questions."); }
  return deleteRow_(map[entity], id);
}

function deleteRow_(n, id) {
  if (!id) throw new Error("Missing record ID.");
  const sh = sheet_(n);
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) { sh.deleteRow(i + 1); return { ok: true, success: true }; }
  throw new Error("Record not found.");
}

function normalizeType_(t) {
  const s = String(t || "").trim().toLowerCase();
  const map = {
    mcq: "MCQ",
    cq: "CQ",
    sq: "Short Question",
    "short question": "Short Question",
    "broad question": "Broad Question",
    broad: "Broad Question",
    "image-based question": "Image-based Question",
    "image-based": "Image-based Question",
    image: "Image-based Question"
  };
  return map[s] || "MCQ";
}

function findOrCreateAcademic_(cacheList, sheetName, rawName, extra) {
  const name = String(rawName || "").trim();
  if (!name) return null;
  let found = cacheList.find(x => String(x.name).trim().toLowerCase() === name.toLowerCase() && (!extra.classId || String(x.classId) === String(extra.classId)));
  if (found) return found;
  const sh = sheet_(sheetName);
  const now = new Date().toISOString();
  const id = Utilities.getUuid();
  const h = QBP.HEADERS[sheetName];
  const data = Object.assign({ id, name, createdAt: now, updatedAt: now }, extra);
  sh.appendRow(h.map(k => data[k] !== undefined ? data[k] : ""));
  cacheList.push(data);
  return data;
}

function findOrCreateChapter_(cacheList, rawName, subjectId, classId) {
  const name = String(rawName || "").trim();
  if (!name) return null;
  let found = cacheList.find(x => String(x.name).trim().toLowerCase() === name.toLowerCase() && String(x.subjectId) === String(subjectId));
  if (found) return found;
  const sh = sheet_("Chapters");
  const now = new Date().toISOString();
  const id = Utilities.getUuid();
  const data = { id, name, subjectId, classId, number: cacheList.length + 1, createdAt: now, updatedAt: now };
  sh.appendRow(QBP.HEADERS.Chapters.map(k => data[k] !== undefined ? data[k] : ""));
  cacheList.push(data);
  return data;
}

function findOrCreateTopic_(cacheList, rawName, chapterId) {
  const name = String(rawName || "").trim();
  if (!name) return null;
  let found = cacheList.find(x => String(x.name).trim().toLowerCase() === name.toLowerCase() && String(x.chapterId) === String(chapterId));
  if (found) return found;
  const sh = sheet_("Topics");
  const now = new Date().toISOString();
  const id = Utilities.getUuid();
  const data = { id, name, chapterId, createdAt: now, updatedAt: now };
  sh.appendRow(QBP.HEADERS.Topics.map(k => data[k] !== undefined ? data[k] : ""));
  cacheList.push(data);
  return data;
}

function savePaper_(r) {
  const id = Utilities.getUuid();
  write_("QuestionPapers", id, {
    title: r.title || "Untitled Paper", institution: r.institution || "", subjectId: r.subjectId || "",
    classId: r.classId || "", examName: r.examName || r.title || "", examYear: r.examYear || "",
    time: r.time || "", fullMarks: r.fullMarks || "", layout: r.layout || "2",
    paperSize: r.paperSize || "A4", orientation: r.orientation || "Portrait", instructions: r.instructions || ""
  });
  const items = r.items || [];
  if (items.length > 0) {
    const pqSh = sheet_("PaperQuestions");
    pqSh.getRange(pqSh.getLastRow() + 1, 1, items.length, 6).setValues(
      items.map((x, idx) => [Utilities.getUuid(), id, x.questionId, x.section || "", x.order || idx + 1, x.marks || 1])
    );
  }
  return { ok: true, success: true, id };
}

function backupDatabase_() {
  const ss = ss_();
  const snapshotUrl = createSpreadsheetSnapshot_(ss, "FullBackup");
  const dump = {};
  Object.keys(QBP.HEADERS).forEach(name => { dump[name] = list_(name); });
  return { ok: true, success: true, snapshotUrl, timestamp: new Date().toISOString(), dump };
}

function restoreDatabase_(backupData) {
  if (!backupData || typeof backupData !== "object") throw new Error("Invalid backup JSON file.");
  const ss = ss_();
  createSpreadsheetSnapshot_(ss, "PreRestore_SafetyBackup");
  Object.keys(QBP.HEADERS).forEach(name => {
    if (Array.isArray(backupData[name])) {
      const sh = sheet_(name);
      const headers = QBP.HEADERS[name];
      sh.clearContents();
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      styleHeader_(sh, headers.length);
      if (backupData[name].length > 0) {
        const rows = backupData[name].map(item => headers.map(h => typeof item[h] === "object" && item[h] !== null ? JSON.stringify(item[h]) : (item[h] ?? "")));
        sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
      }
    }
  });
  return { ok: true, success: true, message: "Database restored successfully." };
}

function imageStart_(r) {
  const id = Utilities.getUuid();
  CacheService.getScriptCache().put("imgmeta_" + id, JSON.stringify({ name: r.name || "question.jpg", mime: r.mime || "image/jpeg", total: Number(r.total) || 0 }), 21600);
  return { ok: true, success: true, uploadId: id };
}

function imageChunk_(r) {
  if (!r.uploadId || r.chunk == null) throw new Error("Invalid image chunk.");
  CacheService.getScriptCache().put("img_" + r.uploadId + "_" + r.index, r.chunk, 21600);
  return { ok: true, success: true };
}

function imageFinish_(r) {
  const cache = CacheService.getScriptCache(), meta = JSON.parse(cache.get("imgmeta_" + r.uploadId) || "null");
  if (!meta) throw new Error("Image upload expired. Retry.");
  const chunks = [];
  for (let i = 0; i < Number(r.total); i++) {
    const part = cache.get("img_" + r.uploadId + "_" + i);
    if (part === null) throw new Error("Missing image chunk " + i);
    chunks.push(part);
  }
  const blob = Utilities.newBlob(Utilities.base64Decode(chunks.join("")), meta.mime, meta.name);
  const folders = DriveApp.getFoldersByName("QuestionBankPro_Images");
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder("QuestionBankPro_Images");
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  cache.remove("imgmeta_" + r.uploadId);
  for (let i = 0; i < chunks.length; i++) cache.remove("img_" + r.uploadId + "_" + i);
  return { ok: true, success: true, url: "https://drive.google.com/uc?export=view&id=" + file.getId(), fileId: file.getId() };
}
function academicFromRow_(list, sheet, name, id, parents) {
  const norm = x => String(x ?? "").normalize("NFC").trim().toLowerCase().replace(/\s+/g," ");
  const n = String(name ?? "").trim();
  const match = list.find(x => Object.keys(parents).every(k => String(x[k] || "") === String(parents[k] || "")) && (n ? norm(x.name) === norm(n) : id && String(x.id) === String(id)));
  if (match || !n) return match;
  const key = [sheet, ...Object.values(parents), norm(n)].join("|");
  const stable = "auto_" + Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,key).map(x => (x & 255).toString(16).padStart(2,"0")).join("").slice(0,32);
  const obj = {id:stable,name:n,...parents}; list.push(obj); return obj;
}
function academicLists_() {
  const lists = [list_("Classes"),list_("Subjects"),list_("Chapters"),list_("Topics")];
  readAllQuestionsNormalized_(...lists); return lists;
}

// Legacy callers continue to receive complete snapshots. Turbo clients send one
// digest per block, allowing additions, edits, deletions and reordering.
function bootstrapResponse_(request) {
  const response = bootstrap_();
  if (request.protocol !== 1) return response;
  const questions = response.data.questions;
  const blocks = [];
  const changes = {};
  const previous = Array.isArray(request.blocks) ? request.blocks : [];
  for (let start = 0; start < questions.length; start += 256) {
    const rows = questions.slice(start, start + 256);
    const digest = Utilities.base64EncodeWebSafe(Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256, JSON.stringify(rows), Utilities.Charset.UTF_8));
    const index = blocks.length;
    blocks.push(digest);
    if (previous[index] !== digest) changes[index] = rows;
  }
  delete response.data.questions;
  response.delta = {blocks, changes};
  return response;
}
