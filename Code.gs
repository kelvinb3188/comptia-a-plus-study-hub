const SPREADSHEET_ID = '113mVrCiweHM4UxYAiIxO0H4GUf74gAD-Nr36DOo2LwY';
const USERS_SHEET_NAME = 'Users';
const SCORES_SHEET_NAME = 'Exam_Scores';

function getDbSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getOrCreateSheets_() {
  const ss = getDbSpreadsheet_();
  let usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!usersSheet) {
    usersSheet = ss.insertSheet(USERS_SHEET_NAME);
    usersSheet.appendRow(['First Name', 'Last Name', 'Username/Email Address', 'Password', 'Score', 'Score Date']);
  }

  let scoresSheet = ss.getSheetByName(SCORES_SHEET_NAME);
  if (!scoresSheet) {
    scoresSheet = ss.insertSheet(SCORES_SHEET_NAME);
    scoresSheet.appendRow(['Timestamp', 'Username', 'Exam_Type', 'Score', 'Percentage', 'Missed_Count']);
  }

  return { usersSheet, scoresSheet };
}

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action === 'questions') {
    const examType = e.parameter.examType || 'core1';
    return jsonResponse_({ success: true, questions: getExamQuestions(examType) });
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('CompTIA A+ Study Hub')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = payload.action;

    if (action === 'register') {
      return jsonResponse_(registerUser(payload.firstName, payload.lastName, payload.usernameOrEmail, payload.password));
    }
    if (action === 'login') {
      return jsonResponse_(authenticateUser(payload.usernameOrEmail, payload.password));
    }
    if (action === 'questions') {
      return jsonResponse_({ success: true, questions: getExamQuestions(payload.examType || 'core1') });
    }
    if (action === 'updateScore') {
      return jsonResponse_(updateUserScore(
        payload.username,
        payload.examType,
        payload.score,
        payload.total,
        payload.missedCount
      ));
    }
    return jsonResponse_({ success: false, message: 'Unknown action' });
  } catch (err) {
    return jsonResponse_({ success: false, message: err.message || String(err) });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function registerUser(firstName, lastName, usernameOrEmail, password) {
  const cleanFirst = String(firstName || '').trim();
  const cleanLast = String(lastName || '').trim();
  const cleanUser = String(usernameOrEmail || '').trim();
  const cleanPass = String(password || '');

  if (!cleanFirst || !cleanLast || !cleanUser || !cleanPass) {
    return { success: false, message: 'All fields are required.' };
  }

  const { usersSheet } = getOrCreateSheets_();
  const data = usersSheet.getDataRange().getValues();
  const targetLower = cleanUser.toLowerCase();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2] || '').trim().toLowerCase() === targetLower) {
      return { success: false, message: 'Username/Email Address already exists. Please log in.' };
    }
  }

  usersSheet.appendRow([cleanFirst, cleanLast, cleanUser, cleanPass, '', '']);
  return {
    success: true,
    firstName: cleanFirst,
    lastName: cleanLast,
    username: cleanUser
  };
}

function authenticateUser(usernameOrEmail, password) {
  const cleanUser = String(usernameOrEmail || '').trim().toLowerCase();
  const cleanPass = String(password || '').trim();
  if (!cleanUser || !cleanPass) {
    return { success: false, message: 'account not found' };
  }

  const { usersSheet } = getOrCreateSheets_();
  const data = usersSheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const rowFirst = String(data[i][0] || '').trim();
    const rowLast = String(data[i][1] || '').trim();
    const rowUser = String(data[i][2] || '').trim().toLowerCase();
    const rowPass = String(data[i][3] || '').trim();

    if (rowUser === cleanUser && rowPass === cleanPass) {
      return {
        success: true,
        firstName: rowFirst,
        lastName: rowLast,
        username: String(data[i][2] || '').trim()
      };
    }
  }

  return { success: false, message: 'account not found' };
}

function updateUserScore(username, examType, score, total, missedCount) {
  const cleanUser = String(username || '').trim();
  if (!cleanUser) return { success: false, message: 'Missing username' };

  const { usersSheet, scoresSheet } = getOrCreateSheets_();
  const pctNum = total > 0 ? Math.round((score / total) * 1000) / 10 : 0;
  const pctStr = pctNum.toFixed(1) + '%';
  const scoreStr = score + '/' + total;
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  const dateOnly = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  scoresSheet.appendRow([nowStr, cleanUser, examType, scoreStr, pctStr, missedCount]);

  // Keep only top 5 scores for this user in Exam_Scores
  const allScores = scoresSheet.getDataRange().getValues();
  const userRows = [];
  const otherRows = [allScores[0]];

  for (let i = 1; i < allScores.length; i++) {
    if (String(allScores[i][1] || '').trim().toLowerCase() === cleanUser.toLowerCase()) {
      userRows.push(allScores[i]);
    } else {
      otherRows.push(allScores[i]);
    }
  }

  userRows.sort(function (a, b) {
    const pctA = parseFloat(String(a[4] || '0').replace('%', '')) || 0;
    const pctB = parseFloat(String(b[4] || '0').replace('%', '')) || 0;
    return pctB - pctA;
  });

  const top5Rows = userRows.slice(0, 5);
  const rebuilt = otherRows.concat(top5Rows);

  scoresSheet.clearContents();
  scoresSheet.getRange(1, 1, rebuilt.length, rebuilt[0].length).setValues(rebuilt);

  // Update best score summary on Users tab
  const usersData = usersSheet.getDataRange().getValues();
  const bestPct = top5Rows.length > 0 ? String(top5Rows[0][4]) : pctStr;
  for (let r = 1; r < usersData.length; r++) {
    if (String(usersData[r][2] || '').trim().toLowerCase() === cleanUser.toLowerCase()) {
      usersSheet.getRange(r + 1, 5, 1, 2).setValues([[bestPct, dateOnly]]);
      break;
    }
  }

  const topScores = top5Rows.map(function (row) {
    return {
      examType: String(row[2] || ''),
      score: String(row[3] || ''),
      percentage: String(row[4] || '')
    };
  });

  return { success: true, topScores: topScores };
}
