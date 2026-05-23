// =============================================================
// Code.gs — CSC Mock Examination Portal
// Google Apps Script Backend
// v2.1.0 — Fixed: String() casting on all ID comparisons
// =============================================================
// SHEET NAMES (must match exactly in your Google Spreadsheet)
// Sheet 1: Users
// Sheet 2: Exams
// Sheet 3: Questions
// Sheet 4: Results
// =============================================================

var SHEET_USERS     = "Users";
var SHEET_EXAMS     = "Exams";
var SHEET_QUESTIONS = "Questions";
var SHEET_RESULTS   = "Results";

// =============================================================
// MAIN ENTRY POINT
// =============================================================
function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var action  = payload.action;

    switch (action) {
      case "register":       return respond(registerUser(payload));
      case "login":          return respond(loginUser(payload));
      case "updateUser":     return respond(updateUser(payload));
      case "getUsers":       return respond(getUsers());
      case "createExam":     return respond(createExam(payload));
      case "getExams":       return respond(getExams());
      case "getExamDetails": return respond(getExamDetails(payload));
      case "updateExam":     return respond(updateExam(payload));
      case "deleteExam":     return respond(deleteExam(payload));
      case "getQuestions":   return respond(getQuestions(payload));
      case "submitExam":     return respond(submitExam(payload));
      case "getUserHistory": return respond(getUserHistory(payload));
      case "getAllResults":  return respond(getAllResults());
      default:
        return respond({ success: false, message: "Unknown action: " + action });
    }
  } catch (err) {
    return respond({ success: false, message: "Server error: " + err.message });
  }
}

// =============================================================
// RESPONSE HELPER
// =============================================================
function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// =============================================================
// SHEET HELPERS
// =============================================================
function getSheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    initSheetHeaders(sheet, name);
  }
  return sheet;
}

function initSheetHeaders(sheet, name) {
  var headers = {
    "Users":     ["id", "name", "email", "phone", "department", "position", "password", "role", "createdAt"],
    "Exams":     ["id", "title", "desc", "createdAt"],
    "Questions": ["id", "examId", "question", "a", "b", "c", "d", "answer"],
    "Results":   ["id", "userId", "userName", "examId", "examTitle", "score", "percentage", "passFail", "correct", "wrong", "dateTaken"]
  };
  if (headers[name]) {
    sheet.getRange(1, 1, 1, headers[name].length).setValues([headers[name]]);
    sheet.getRange(1, 1, 1, headers[name].length)
      .setFontWeight("bold")
      .setBackground("#1a2340")
      .setFontColor("#c9a84c");
  }
}

function sheetToObjects(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  var headers = data[0];
  return data.slice(1).map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) { obj[h] = row[i]; });
    return obj;
  });
}

function generateId() {
  return Date.now().toString(36) + Math.random().toString(36).substr(2, 5);
}

function sanitize(val) {
  if (typeof val !== "string") return val;
  val = val.trim();
  if (val.length > 0 && ['=', '+', '-', '@'].indexOf(val[0]) !== -1) {
    val = "'" + val;
  }
  return val;
}

// =============================================================
// AUTH — REGISTER
// =============================================================
function registerUser(payload) {
  var sheet = getSheet(SHEET_USERS);
  var users = sheetToObjects(sheet);

  var exists = users.some(function(u) {
    return u.email.toLowerCase() === payload.email.toLowerCase();
  });
  if (exists) {
    return { success: false, message: "An account with this email already exists." };
  }

  var id  = generateId();
  var now = new Date().toISOString();
  sheet.appendRow([
    id,
    sanitize(payload.fullName),
    sanitize(payload.email.toLowerCase()),
    sanitize(payload.phone),
    sanitize(payload.department),
    sanitize(payload.position),
    payload.password,
    "employee",
    now
  ]);

  return { success: true, message: "Account created successfully." };
}

// =============================================================
// AUTH — LOGIN
// =============================================================
function loginUser(payload) {
  var sheet = getSheet(SHEET_USERS);
  var users = sheetToObjects(sheet);

  var user = users.find(function(u) {
    return u.email.toLowerCase() === payload.email.toLowerCase() &&
           u.password === payload.password;
  });

  if (!user) {
    return { success: false, message: "Invalid email or password." };
  }

  return {
    success: true,
    user: {
      id:         user.id,
      name:       user.name,
      email:      user.email,
      phone:      user.phone,
      department: user.department,
      position:   user.position,
      role:       user.role || "employee"
    }
  };
}

// =============================================================
// USER — UPDATE PROFILE
// =============================================================
function updateUser(payload) {
  var sheet   = getSheet(SHEET_USERS);
  var data    = sheet.getDataRange().getValues();
  var headers = data[0];
  var idCol   = headers.indexOf("id");

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === String(payload.userId)) { 
      var row = i + 1;
      sheet.getRange(row, headers.indexOf("name")       + 1).setValue(sanitize(payload.name       || ""));
      sheet.getRange(row, headers.indexOf("email")      + 1).setValue(sanitize(payload.email      || ""));
      sheet.getRange(row, headers.indexOf("phone")      + 1).setValue(sanitize(payload.phone      || ""));
      sheet.getRange(row, headers.indexOf("department") + 1).setValue(sanitize(payload.department || ""));
      sheet.getRange(row, headers.indexOf("position")   + 1).setValue(sanitize(payload.position   || ""));
      /* role is intentionally NOT updated here */
      return { success: true };
    }
  }
  return { success: false, message: "User not found." };
}

// =============================================================
// ADMIN — GET ALL USERS
// =============================================================
function getUsers() {
  var sheet = getSheet(SHEET_USERS);
  var users = sheetToObjects(sheet).map(function(u) {
    return {
      id:         u.id,
      name:       u.name,
      email:      u.email,
      phone:      u.phone,
      department: u.department,
      position:   u.position,
      role:       u.role || "employee"
    };
  });
  return { success: true, users: users };
}

// =============================================================
// ADMIN — CREATE EXAM + QUESTIONS
// answer stored as letter: "A", "B", "C", or "D"
// =============================================================
function createExam(payload) {
  var examSheet = getSheet(SHEET_EXAMS);
  var qSheet    = getSheet(SHEET_QUESTIONS);

  var examId = generateId();
  var now    = new Date().toISOString();

  examSheet.appendRow([examId, payload.title, payload.desc || "", now]);

  payload.questions.forEach(function(q) {
    qSheet.appendRow([
      generateId(),
      examId,
      q.question,
      q.a, q.b, q.c, q.d,
      q.answer   // must be "A", "B", "C", or "D"
    ]);
  });

  return { success: true, examId: examId };
}

// =============================================================
// ADMIN — GET EXAM DETAILS (exam + its questions)
// Returns raw letter answer for admin editing
// =============================================================
function getExamDetails(payload) {
  var examSheet = getSheet(SHEET_EXAMS);
  var qSheet    = getSheet(SHEET_QUESTIONS);

  var exams = sheetToObjects(examSheet);
  var exam  = exams.find(function(e) {
    return String(e.id) === String(payload.examId); 
  });
  if (!exam) {
    return { success: false, message: "Exam not found." };
  }

  var allQ      = sheetToObjects(qSheet);
  var questions = allQ
    .filter(function(q) {
      return String(q.examId) === String(payload.examId); 
    })
    .map(function(q) {
      return {
        id:       q.id,
        question: q.question,
        a:        q.a,
        b:        q.b,
        c:        q.c,
        d:        q.d,
        answer:   q.answer   // letter kept as-is for admin editing
      };
    });

  return {
    success: true,
    exam: {
      id:        exam.id,
      title:     exam.title,
      desc:      exam.desc,
      createdAt: exam.createdAt
    },
    questions: questions
  };
}

// =============================================================
// ADMIN — UPDATE EXAM + QUESTIONS
// Strategy: update exam row, delete old questions, insert new ones
// =============================================================
function updateExam(payload) {
  var examSheet   = getSheet(SHEET_EXAMS);
  var examData    = examSheet.getDataRange().getValues();
  var examHeaders = examData[0];
  var examIdCol   = examHeaders.indexOf("id");
  var examRow     = -1;

  for (var i = 1; i < examData.length; i++) {
    if (String(examData[i][examIdCol]) === String(payload.examId)) { 
      examRow = i + 1;
      break;
    }
  }

  if (examRow === -1) {
    return { success: false, message: "Exam not found." };
  }

  examSheet.getRange(examRow, examHeaders.indexOf("title") + 1).setValue(payload.title);
  examSheet.getRange(examRow, examHeaders.indexOf("desc")  + 1).setValue(payload.desc || "");

  var qSheet     = getSheet(SHEET_QUESTIONS);
  var qData      = qSheet.getDataRange().getValues();
  var qHeaders   = qData[0];
  var qExamIdCol = qHeaders.indexOf("examId");

  var rowsToDelete = [];
  for (var j = 1; j < qData.length; j++) {
    if (String(qData[j][qExamIdCol]) === String(payload.examId)) { 
      rowsToDelete.push(j + 1);
    }
  }
  for (var k = rowsToDelete.length - 1; k >= 0; k--) {
    qSheet.deleteRow(rowsToDelete[k]);
  }

  payload.questions.forEach(function(q) {
    qSheet.appendRow([
      generateId(),
      payload.examId,
      q.question,
      q.a, q.b, q.c, q.d,
      q.answer   // must be "A", "B", "C", or "D"
    ]);
  });

  return { success: true };
}

// =============================================================
// ADMIN — DELETE EXAM + ALL ITS QUESTIONS + RESULTS
// =============================================================
function deleteExam(payload) {
  var examId = payload.examId;

  var examSheet = getSheet(SHEET_EXAMS);
  var examData  = examSheet.getDataRange().getValues();
  var examIdCol = examData[0].indexOf("id");
  for (var i = examData.length - 1; i >= 1; i--) {
    if (String(examData[i][examIdCol]) === String(examId)) {
      examSheet.deleteRow(i + 1);
      break;
    }
  }

  var qSheet   = getSheet(SHEET_QUESTIONS);
  var qData    = qSheet.getDataRange().getValues();
  var qExamCol = qData[0].indexOf("examId");
  for (var j = qData.length - 1; j >= 1; j--) {
    if (String(qData[j][qExamCol]) === String(examId)) {
      qSheet.deleteRow(j + 1);
    }
  }

  var rSheet   = getSheet(SHEET_RESULTS);
  var rData    = rSheet.getDataRange().getValues();
  var rExamCol = rData[0].indexOf("examId");
  for (var m = rData.length - 1; m >= 1; m--) {
    if (String(rData[m][rExamCol]) === String(examId)) {
      rSheet.deleteRow(m + 1);
    }
  }

  return { success: true };
}

// =============================================================
// EMPLOYEE — GET EXAMS LIST
// =============================================================
function getExams() {
  var sheet = getSheet(SHEET_EXAMS);
  var exams = sheetToObjects(sheet).map(function(e) {
    return { id: e.id, title: e.title, desc: e.desc, createdAt: e.createdAt };
  });
  return { success: true, exams: exams };
}

// =============================================================
// EMPLOYEE — GET QUESTIONS FOR EXAM
//
// The answer column stores a LETTER: "A", "B", "C", or "D".
//
// Steps per question:
//   1. Build ordered choices array [a, b, c, d].
//   2. Resolve the correct answer TEXT from the letter.
//   3. Shuffle the choices array (Fisher-Yates).
//   4. Find the new index of the correct TEXT after shuffle.
//   5. Return choices (shuffled) + answer as 0-based index.
//
// This guarantees the index always matches the shuffled order.
// =============================================================
function getQuestions(payload) {
  var sheet    = getSheet(SHEET_QUESTIONS);
  var all      = sheetToObjects(sheet);
  var filtered = all.filter(function(q) {
    return String(q.examId) === String(payload.examId); 
  });

  // Shuffle question order (Fisher-Yates)
  for (var i = filtered.length - 1; i > 0; i--) {
    var j   = Math.floor(Math.random() * (i + 1));
    var tmp = filtered[i];
    filtered[i] = filtered[j];
    filtered[j] = tmp;
  }

  var letterToIndex = { "A": 0, "B": 1, "C": 2, "D": 3 };

  var questions = filtered.map(function(q) {
    // Step 1: original ordered choices
    var choices = [
      String(q.a),
      String(q.b),
      String(q.c),
      String(q.d)
    ];

    // Step 2: resolve correct answer TEXT from stored letter
    var answerLetter = String(q.answer).trim().toUpperCase();
    var correctIdx   = letterToIndex[answerLetter];
    if (correctIdx === undefined) correctIdx = 0; // fallback
    var correctText  = choices[correctIdx];

    // Step 3: shuffle choices (Fisher-Yates)
    for (var s = choices.length - 1; s > 0; s--) {
      var r      = Math.floor(Math.random() * (s + 1));
      var swap   = choices[s];
      choices[s] = choices[r];
      choices[r] = swap;
    }

    // Step 4: find where correct answer landed after shuffle
    var newAnswerIndex = choices.indexOf(correctText);

    // Step 5: return shuffled choices + new 0-based index
    return {
      question: q.question,
      choices:  choices,
      answer:   newAnswerIndex
    };
  });

  return { success: true, questions: questions };
}

// =============================================================
// EMPLOYEE — SUBMIT EXAM RESULT
// =============================================================
function submitExam(payload) {
  var sheet = getSheet(SHEET_RESULTS);

  var examTitle = "";
  var examSheet = getSheet(SHEET_EXAMS);
  var exams     = sheetToObjects(examSheet);
  var exam      = exams.find(function(e) {
    return String(e.id) === String(payload.examId); 
  });
  if (exam) examTitle = exam.title;

  var userName  = payload.userId;
  var userSheet = getSheet(SHEET_USERS);
  var users     = sheetToObjects(userSheet);
  var user      = users.find(function(u) {
    return String(u.id) === String(payload.userId); 
  });
  if (user) userName = user.name;

  var now = new Date().toISOString();
  sheet.appendRow([
    generateId(),
    payload.userId,
    userName,
    payload.examId,
    examTitle,
    payload.score,
    payload.percentage,
    payload.passFail,
    payload.correct,
    payload.wrong,
    now
  ]);

  return { success: true };
}

// =============================================================
// EMPLOYEE — GET USER HISTORY
// =============================================================
function getUserHistory(payload) {
  var sheet   = getSheet(SHEET_RESULTS);
  var all     = sheetToObjects(sheet);
  var history = all
    .filter(function(r) {
      return String(r.userId) === String(payload.userId); 
    })
    .map(function(r) {
      return {
        examId:     r.examId,
        examTitle:  r.examTitle || "Examination",
        score:      r.score,
        percentage: r.percentage,
        passFail:   r.passFail,
        correct:    r.correct,
        wrong:      r.wrong,
        dateTaken:  r.dateTaken
      };
    });
  return { success: true, history: history };
}

// =============================================================
// ADMIN — GET ALL RESULTS
// =============================================================
function getAllResults() {
  var sheet   = getSheet(SHEET_RESULTS);
  var results = sheetToObjects(sheet).map(function(r) {
    return {
      id:         r.id,
      userId:     r.userId,
      userName:   r.userName,
      examId:     r.examId,
      examTitle:  r.examTitle,
      score:      r.score,
      percentage: r.percentage,
      passFail:   r.passFail,
      correct:    r.correct,
      wrong:      r.wrong,
      dateTaken:  r.dateTaken
    };
  });
  return { success: true, results: results };
}