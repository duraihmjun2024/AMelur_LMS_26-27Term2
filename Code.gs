/**
 * AMelur-LMS-26-27T2 Backend Engine (Code.gs)
 * Linked Spreadsheet & Google Drive Folder:
 *  - SS_ID: AMelur-LMS-26-27T2 (GameCodes, Users, GameRecords, GameData, VoiceQA)
 *  - AUDIO_FOLDER_ID: 1hr9EXGweLgDhYTyDwP-MyHJcc6-Ua2Fp (Private: User & Admin Recall Only)
 */

const SS_ID = "1Hcrml0_nMCaoDZiyMr9fvBFseBpPUtRT-0ZhOmcHOBY";
const AUDIO_FOLDER_ID = "1hr9EXGweLgDhYTyDwP-MyHJcc6-Ua2Fp";
const ADMIN_PASSCODE = "pups";
const TIMEZONE = "Asia/Kolkata";

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const action = params.action || "";

  // JSON API mode (for GitHub Pages / external fetch calls)
  if (action) {
    return handleApiRequest_(params);
  }

  // Direct GAS Web App HTML mode
  const page = (params.page || "index").toLowerCase();
  const templateFile = (page === "m514" || page === "m05") ? "T2_NovW3_M514a" : "index";
  const tpl = HtmlService.createTemplateFromFile(templateFile);
  tpl.initialStudentId = params.studentId || params.stuId || "";
  tpl.initialGameCode = params.gameCode || "M514";
  tpl.initialLevel = params.level || "";
  tpl.initialTrial = params.trial || "";
  tpl.webAppUrl = ScriptApp.getService().getUrl();

  return tpl.evaluate()
    .setTitle("AMelur-LMS-26-27T2 | PUPS Anjalam Melur")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    let payload = {};
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "";
    const contentType = (e && e.postData && e.postData.type) ? String(e.postData.type) : "";

    if (raw && contentType.indexOf("application/json") !== -1) {
      payload = JSON.parse(raw);
    } else if (e && e.parameter && Object.keys(e.parameter).length > 0) {
      payload = Object.assign({}, e.parameter);
    } else if (raw) {
      try {
        payload = JSON.parse(raw);
      } catch (jsonErr) {
        payload = parseFormUrlEncoded_(raw);
      }
    }

    const action = String(payload.action || "saveGameData").trim();

    if (action === "registerUser" || action === "registerStudent") {
      return jsonResponse_(registerUser(payload));
    }
    if (action === "saveVoiceQA") {
      return jsonResponse_(saveVoiceRecording(payload));
    }
    if (action === "recallAudio") {
      return jsonResponse_(recallStudentAudio_(payload));
    }
    return jsonResponse_(saveGameRecord(payload));
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function parseFormUrlEncoded_(raw) {
  const out = {};
  if (!raw) return out;
  raw.split("&").forEach(function(pair) {
    const idx = pair.indexOf("=");
    if (idx === -1) return;
    const k = decodeURIComponent(pair.slice(0, idx).replace(/\+/g, " "));
    const v = decodeURIComponent(pair.slice(idx + 1).replace(/\+/g, " "));
    out[k] = v;
  });
  return out;
}

function handleApiRequest_(params) {
  try {
    const action = params.action;
    if (action === "getUser") {
      return jsonResponse_(lookupUserById(params.studentId || ""));
    }
    if (action === "getDashboard") {
      return jsonResponse_(getStudentDashboardData(params.studentId || "", params.gameCode || "M514"));
    }
    if (action === "getInitialData" || action === "getRecords") {
      return jsonResponse_(getInitialPortalData());
    }
    if (action === "getAudioFiles") {
      return jsonResponse_(getDriveAudioFiles_(params));
    }
    if (action === "recallAudio") {
      return jsonResponse_(recallStudentAudio_(params));
    }
    return jsonResponse_({ ok: false, error: "Unknown action: " + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Verifies whether the caller is Admin or the authorized Student owner
 */
function isAuthorizedForAudio_(params, targetShortCode, targetDbStuId) {
  const adminKey = String(params.adminKey || params.adminPass || "").trim().toLowerCase();
  if (adminKey && adminKey === ADMIN_PASSCODE.toLowerCase()) {
    return { authorized: true, role: "admin" };
  }

  const reqShort = String(params.shortCode || params.studentId || "").trim().toUpperCase().slice(0, 4);
  const reqDbId = String(params.dbStuId || params.longStuId || params.studentId || "").trim().toUpperCase();
  const cleanTargetShort = String(targetShortCode || "").trim().toUpperCase().slice(0, 4);
  const cleanTargetDbId = String(targetDbStuId || "").trim().toUpperCase();

  if (!reqShort || reqShort === "GUES" || reqShort === "GUEST") {
    return { authorized: false, role: "guest" };
  }

  // Exact 15-char DB ID match when available
  if (cleanTargetDbId && cleanTargetDbId.length >= 10 && reqDbId && reqDbId.length >= 10) {
    if (reqDbId === cleanTargetDbId) {
      return { authorized: true, role: "student" };
    }
    return { authorized: false, role: "mismatch" };
  }

  // Fallback 4-character ShortCode match
  if (cleanTargetShort && reqShort === cleanTargetShort) {
    return { authorized: true, role: "student" };
  }

  return { authorized: false, role: "unauthorized" };
}

/**
 * Saves base64 audio recording from Student Q&A Reply strictly into AUDIO_FOLDER_ID
 * (Private: No public link sharing; accessible only to Admin and authorized Student)
 */
function saveAudioBlobToDrive_(payload) {
  const b64 = String(payload.audioBase64 || "").trim();
  if (!b64) return { ok: false, fileUrl: "", fileId: "" };

  const folder = DriveApp.getFolderById(AUDIO_FOLDER_ID);
  const mimeType = String(payload.audioMime || "audio/webm").split(";")[0].trim() || "audio/webm";
  let ext = "webm";
  if (mimeType.indexOf("ogg") !== -1) ext = "ogg";
  else if (mimeType.indexOf("mp4") !== -1 || mimeType.indexOf("m4a") !== -1) ext = "m4a";
  else if (mimeType.indexOf("mpeg") !== -1 || mimeType.indexOf("mp3") !== -1) ext = "mp3";
  else if (mimeType.indexOf("wav") !== -1) ext = "wav";

  const gameCode = String(payload.gameCode || "M514").trim().toUpperCase();
  const shortCode = String(payload.shortCode || payload.studentId || "STU").trim().toUpperCase().slice(0, 4);
  const dbStuId = String(payload.dbStuId || payload.longStuId || payload.studentId || shortCode).trim().toUpperCase();
  const levelTag = String(payload.level || "Level1").trim().replace(/[^A-Za-z0-9.-]/g, "");
  const trialTag = String(payload.trialId || "T1").trim().replace(/[^A-Za-z0-9.-]/g, "");
  const stamp = Utilities.formatDate(new Date(), TIMEZONE, "yyyyMMdd_HHmmss");
  const fileName = [gameCode, shortCode, levelTag, trialTag, stamp].join("_") + "." + ext;

  const decoded = Utilities.base64Decode(b64);
  const blob = Utilities.newBlob(decoded, mimeType, fileName);
  const file = folder.createFile(blob);

  // Enforce private sharing (only owner/admin has direct Drive access)
  try {
    file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  } catch (shareErr) {
    // Inherited private folder permissions apply
  }

  return {
    ok: true,
    fileId: file.getId(),
    fileName: fileName,
    shortCode: shortCode,
    dbStuId: dbStuId,
    fileUrl: "drive://private/" + file.getId()
  };
}

/**
 * Handles standalone "Save Voice" button click from the game page
 */
function saveVoiceRecording(payload) {
  const savedAudio = saveAudioBlobToDrive_(payload);
  if (!savedAudio.ok) {
    return { ok: false, error: "No audio data received." };
  }

  const ss = SpreadsheetApp.openById(SS_ID);
  let vqSheet = ss.getSheetByName("VoiceQA");
  if (!vqSheet) {
    vqSheet = ss.insertSheet("VoiceQA");
    vqSheet.appendRow([
      "Timestamp", "GameCode", "StudentId", "ShortCode", "Name",
      "School", "Level", "TrialId", "Medium", "UsedTime",
      "FileName", "DriveFileId", "QuestionSummary"
    ]);
  }

  const nowStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
  const rawId = String(payload.dbStuId || payload.longStuId || payload.studentId || payload.shortCode || "").trim().toUpperCase();
  const shortCode = String(payload.shortCode || rawId.slice(0, 4)).trim().toUpperCase();

  vqSheet.appendRow([
    nowStr,
    String(payload.gameCode || "M514").trim().toUpperCase(),
    rawId,
    shortCode,
    String(payload.name || "").trim(),
    String(payload.school || "PUPS Anjalam Melur").trim(),
    String(payload.level || "").trim(),
    String(payload.trialId || "").trim(),
    String(payload.medium || "EN").trim(),
    String(payload.usedTime || "00:00:00").trim(),
    savedAudio.fileName,
    savedAudio.fileId,
    String(payload.questionSummary || "").trim()
  ]);

  return {
    ok: true,
    saved: true,
    fileId: savedAudio.fileId,
    fileName: savedAudio.fileName,
    shortCode: shortCode
  };
}

/**
 * Recalls and streams Base64 audio from AUDIO_FOLDER_ID ONLY for the authorized Student or Admin
 */
function recallStudentAudio_(params) {
  const reqShort = String(params.targetShortCode || params.shortCode || params.studentId || "").trim().toUpperCase().slice(0, 4);
  const reqDbId = String(params.dbStuId || params.longStuId || params.studentId || "").trim().toUpperCase();
  const reqGame = String(params.gameCode || "").trim().toUpperCase();
  const reqLevel = String(params.level || "").trim();
  const reqTrial = String(params.trialId || "").trim();
  const requestedFileId = String(params.fileId || "").trim();

  if (!reqShort && !requestedFileId) {
    return { ok: false, error: "Student Short Code is required to recall audio." };
  }

  const ss = SpreadsheetApp.openById(SS_ID);
  const vqSheet = ss.getSheetByName("VoiceQA");
  let matchedRow = null;

  if (vqSheet && vqSheet.getLastRow() > 1) {
    const rows = vqSheet.getDataRange().getValues();
    // Search newest to oldest
    for (let i = rows.length - 1; i >= 1; i--) {
      const rGame = String(rows[i][1] || "").trim().toUpperCase();
      const rStuId = String(rows[i][2] || "").trim().toUpperCase();
      const rShort = String(rows[i][3] || rStuId.slice(0, 4)).trim().toUpperCase();
      const rLevel = String(rows[i][6] || "").trim();
      const rTrial = String(rows[i][7] || "").trim();
      const rFileId = String(rows[i][11] || "").trim();

      if (requestedFileId && rFileId === requestedFileId) {
        matchedRow = {
          timestamp: String(rows[i][0] || ""),
          gameCode: rGame,
          studentId: rStuId,
          shortCode: rShort,
          name: String(rows[i][4] || ""),
          level: rLevel,
          trialId: rTrial,
          fileName: String(rows[i][10] || ""),
          fileId: rFileId
        };
        break;
      }

      if (reqShort && rShort === reqShort) {
        const gameOk = !reqGame || rGame === reqGame || rGame.indexOf(reqGame) !== -1 || reqGame.indexOf(rGame) !== -1;
        const levelOk = !reqLevel || rLevel === reqLevel;
        const trialOk = !reqTrial || rTrial === reqTrial;

        if (gameOk && levelOk && trialOk) {
          matchedRow = {
            timestamp: String(rows[i][0] || ""),
            gameCode: rGame,
            studentId: rStuId,
            shortCode: rShort,
            name: String(rows[i][4] || ""),
            level: rLevel,
            trialId: rTrial,
            fileName: String(rows[i][10] || ""),
            fileId: rFileId
          };
          break;
        }
        // Keep latest recording for this student as fallback if exact level/trial hasn't been recorded yet
        if (!matchedRow) {
          matchedRow = {
            timestamp: String(rows[i][0] || ""),
            gameCode: rGame,
            studentId: rStuId,
            shortCode: rShort,
            name: String(rows[i][4] || ""),
            level: rLevel,
            trialId: rTrial,
            fileName: String(rows[i][10] || ""),
            fileId: rFileId
          };
        }
      }
    }
  }

  // Fallback: scan Drive folder AUDIO_FOLDER_ID directly if VoiceQA row was not logged
  if (!matchedRow) {
    const folder = DriveApp.getFolderById(AUDIO_FOLDER_ID);
    const files = folder.getFiles();
    let latestFile = null;
    let latestTime = 0;

    while (files.hasNext()) {
      const f = files.next();
      const fname = f.getName().toUpperCase();
      if (requestedFileId && f.getId() === requestedFileId) {
        latestFile = f;
        break;
      }
      if (reqShort && fname.indexOf("_" + reqShort + "_") !== -1) {
        const created = f.getLastUpdated().getTime();
        if (created >= latestTime) {
          latestTime = created;
          latestFile = f;
        }
      }
    }

    if (latestFile) {
      matchedRow = {
        timestamp: Utilities.formatDate(latestFile.getLastUpdated(), TIMEZONE, "yyyy-MM-dd HH:mm:ss"),
        gameCode: reqGame || "M514",
        studentId: reqDbId || reqShort,
        shortCode: reqShort,
        name: "",
        level: reqLevel,
        trialId: reqTrial,
        fileName: latestFile.getName(),
        fileId: latestFile.getId()
      };
    }
  }

  if (!matchedRow || !matchedRow.fileId) {
    return {
      ok: false,
      notFound: true,
      error: "No saved voice recording found in Drive for " + reqShort + "."
    };
  }

  // Enforce strict User-or-Admin access check
  const auth = isAuthorizedForAudio_(params, matchedRow.shortCode, matchedRow.studentId);
  if (!auth.authorized) {
    return {
      ok: false,
      unauthorized: true,
      error: "Access denied. Only student " + matchedRow.shortCode + " or Admin can recall this audio."
    };
  }

  try {
    const driveFile = DriveApp.getFileById(matchedRow.fileId);
    // Verify file resides inside AUDIO_FOLDER_ID
    const parents = driveFile.getParents();
    let inTargetFolder = false;
    while (parents.hasNext()) {
      if (parents.next().getId() === AUDIO_FOLDER_ID) {
        inTargetFolder = true;
        break;
      }
    }
    if (!inTargetFolder) {
      return { ok: false, error: "File does not belong to the authorized LMS audio folder." };
    }

    const blob = driveFile.getBlob();
    const mimeType = blob.getContentType() || "audio/webm";
    const base64Audio = Utilities.base64Encode(blob.getBytes());

    return {
      ok: true,
      role: auth.role,
      shortCode: matchedRow.shortCode,
      level: matchedRow.level,
      trialId: matchedRow.trialId,
      timestamp: matchedRow.timestamp,
      fileName: matchedRow.fileName,
      mimeType: mimeType,
      audioBase64: base64Audio
    };
  } catch (err) {
    return { ok: false, error: "Unable to read audio file from Drive: " + err.message };
  }
}

/**
 * Lists audio metadata (without public links) for authorized Admin or Student
 */
function getDriveAudioFiles_(params) {
  try {
    const folder = DriveApp.getFolderById(AUDIO_FOLDER_ID);
    const prefix = String(params.gameCode || "").trim().toUpperCase();
    const reqShort = String(params.shortCode || params.studentId || "").trim().toUpperCase().slice(0, 4);
    const isAdmin = String(params.adminKey || "").trim().toLowerCase() === ADMIN_PASSCODE.toLowerCase();

    const filesList = [];
    const files = folder.getFiles();
    while (files.hasNext()) {
      const f = files.next();
      const name = f.getName();
      const mime = f.getMimeType() || "";
      const isAudio = mime.indexOf("audio/") === 0 || /\.(mp3|wav|ogg|m4a|aac|webm)$/i.test(name);
      if (!isAudio) continue;
      if (prefix && name.toUpperCase().indexOf(prefix) === -1) continue;

      const parts = name.split("_");
      const fileShortCode = (parts[1] || "").toUpperCase();
      if (!isAdmin && (!reqShort || fileShortCode !== reqShort)) {
        continue;
      }

      filesList.push({
        id: f.getId(),
        name: name,
        shortCode: fileShortCode,
        mimeType: mime
      });
    }

    return {
      ok: true,
      folderId: AUDIO_FOLDER_ID,
      count: filesList.length,
      files: filesList
    };
  } catch (err) {
    return {
      ok: false,
      folderId: AUDIO_FOLDER_ID,
      error: "Unable to read audio folder: " + err.message,
      files: []
    };
  }
}

/**
 * Loads initial portal data: all registered users and all game records from AMelur-LMS-26-27T2
 */
function getInitialPortalData() {
  const ss = SpreadsheetApp.openById(SS_ID);
  const usersMap = buildUsersMap_(ss);
  const records = readAllGameRecords_(ss);
  const todayStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");

  return {
    ok: true,
    today: todayStr,
    users: usersMap,
    records: records
  };
}

/**
 * Resolves a StudentId (15-char or 4-char short code) to user profile in AMelur-LMS-26-27T2
 */
function lookupUserById(rawId) {
  const cleanId = String(rawId || "").trim().toUpperCase();
  if (cleanId.length < 4) {
    return { ok: false, validLength: false, message: "Student ID must be at least 4 characters." };
  }

  const ss = SpreadsheetApp.openById(SS_ID);
  const usersMap = buildUsersMap_(ss);

  if (usersMap[cleanId]) {
    return {
      ok: true,
      validLength: true,
      registered: true,
      user: usersMap[cleanId]
    };
  }

  const recSheet = ss.getSheetByName("GameRecords");
  if (recSheet && recSheet.getLastRow() > 1) {
    const data = recSheet.getDataRange().getValues();
    for (let i = data.length - 1; i >= 1; i--) {
      const rowId = String(data[i][2] || "").trim().toUpperCase();
      if (rowId === cleanId || rowId.slice(0, 4) === cleanId.slice(0, 4)) {
        return {
          ok: true,
          validLength: true,
          registered: true,
          user: {
            studentId: rowId,
            shortCode: rowId.slice(0, 4),
            name: String(data[i][3] || "").trim(),
            school: String(data[i][4] || "PUPS Anjalam Melur").trim(),
            whatsapp: String(data[i][5] || "").trim(),
            userType: "Student"
          }
        };
      }
    }
  }

  return {
    ok: true,
    validLength: true,
    registered: false,
    user: null,
    message: "New student code. Please register first."
  };
}

/**
 * Registers a user into AMelur-LMS-26-27T2 -> Users tab
 */
function registerUser(payload) {
  const cleanId = String(payload.longStuId || payload.studentId || "").trim().toUpperCase();
  if (cleanId.length < 4) {
    return { ok: false, error: "Valid StudentId is required." };
  }

  const ss = SpreadsheetApp.openById(SS_ID);
  let userSheet = ss.getSheetByName("Users");
  if (!userSheet) {
    userSheet = ss.insertSheet("Users");
    userSheet.appendRow([
      "Timestamp", "StudentId", "UserType", "EmisNumber", "Dob",
      "Name", "FirstName", "LastName", "FatherName", "MotherName",
      "Cell", "Whatsapp", "School", "Place", "Country", "TrialId", "ShortCode", "PinCode"
    ]);
  }

  const existingMap = buildUsersMap_(ss);
  const fullName = String(payload.name || payload.firstName || "").trim();
  const schoolName = payload.school || payload.institution || "PUPS Anjalam Melur";
  const shortCode = String(payload.shortCode || cleanId.slice(0, 4)).trim().toUpperCase();

  if (existingMap[cleanId]) {
    return { ok: true, alreadyExists: true, user: existingMap[cleanId] };
  }

  const nowStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
  const dobFormatted = payload.dob ||
    ((payload.birthDate && payload.birthMonth) ? (payload.birthDate + "-" + payload.birthMonth) : "");

  userSheet.appendRow([
    nowStr,
    cleanId,
    payload.userType || "Student",
    payload.emisNumber || payload.emisId || "",
    dobFormatted,
    fullName,
    payload.firstName || fullName,
    payload.lastName || "",
    payload.fatherName || "",
    payload.motherName || "",
    payload.cell || "",
    payload.whatsapp || "",
    schoolName,
    payload.place || "Anjalam Melur",
    payload.country || "India",
    1,
    shortCode,
    payload.pinCode || ""
  ]);

  return {
    ok: true,
    registered: true,
    user: {
      studentId: cleanId,
      shortCode: shortCode,
      name: fullName,
      school: schoolName,
      whatsapp: payload.whatsapp || "",
      userType: payload.userType || "Student"
    }
  };
}

/**
 * Returns the 24-trial matrix (L1-T1..L8-T3) + Daily Lock status + Daywise/Trialwise summary
 */
function getStudentDashboardData(rawId, gameCode) {
  const cleanId = String(rawId || "").trim().toUpperCase();
  const code = String(gameCode || "M514").trim().toUpperCase();
  const userLookup = lookupUserById(cleanId);

  if (!userLookup.validLength) {
    return { ok: false, error: "Invalid ID length" };
  }

  const ss = SpreadsheetApp.openById(SS_ID);
  const allRecords = readAllGameRecords_(ss);
  const todayStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");

  const matrix = {};
  for (let l = 1; l <= 8; l++) {
    for (let t = 1; t <= 3; t++) {
      const key = "L" + l + "-T" + t;
      matrix[key] = {
        key: key,
        level: l,
        trial: t,
        score: "-",
        time: "-",
        completed: false,
        playedToday: false,
        date: "",
        timestamp: ""
      };
    }
  }

  const daywiseMap = {};
  let hasAnyRecord = false;
  let playedTodayAny = false;

  allRecords.forEach(function(r) {
    const idMatches = (r.studentId === cleanId || r.shortCode === cleanId.slice(0, 4));
    if (!idMatches || r.gameCode !== code) return;
    hasAnyRecord = true;

    const slotKey = "L" + r.levelNum + "-T" + r.trialId;
    const isToday = (r.dateStr === todayStr);
    if (isToday) playedTodayAny = true;

    if (matrix[slotKey]) {
      matrix[slotKey] = {
        key: slotKey,
        level: r.levelNum,
        trial: r.trialId,
        score: r.levelScore || "-",
        time: r.levelTime || "-",
        completed: true,
        playedToday: isToday,
        date: r.dateStr,
        timestamp: r.timestamp
      };
    }

    if (!daywiseMap[r.dateStr]) {
      daywiseMap[r.dateStr] = {
        date: r.dateStr,
        attempts: 0,
        trials: []
      };
    }
    daywiseMap[r.dateStr].attempts += 1;
    daywiseMap[r.dateStr].trials.push({
      slot: slotKey,
      levelLabel: r.levelLabel,
      trial: r.trialId,
      score: r.levelScore,
      time: r.levelTime,
      totalScore: r.totalScore,
      timestamp: r.timestamp
    });
  });

  let nextSlot = null;
  for (let l = 1; l <= 8; l++) {
    for (let t = 1; t <= 3; t++) {
      const key = "L" + l + "-T" + t;
      if (!matrix[key].completed) {
        nextSlot = matrix[key];
        break;
      }
    }
    if (nextSlot) break;
  }

  const daywiseReport = Object.keys(daywiseMap)
    .sort()
    .reverse()
    .map(function(d) { return daywiseMap[d]; });

  return {
    ok: true,
    today: todayStr,
    studentId: cleanId,
    shortCode: cleanId.slice(0, 4),
    gameCode: code,
    registered: userLookup.registered,
    user: userLookup.user,
    hasAnyRecord: hasAnyRecord,
    playedTodayAny: playedTodayAny,
    nextSlot: nextSlot,
    matrix: matrix,
    daywiseReport: daywiseReport
  };
}

/**
 * Saves a completed trial to AMelur-LMS-26-27T2 -> GameRecords (and uploads attached voice audio privately to Drive)
 */
function saveGameRecord(payload) {
  const cleanId = String(payload.dbStuId || payload.longStuId || payload.studentId || "").trim().toUpperCase();
  const shortCode = String(payload.shortCode || cleanId.slice(0, 4)).trim().toUpperCase();
  const code = String(payload.gameCode || "M514").trim().toUpperCase();

  let levelNum = Number(payload.levelNum || 0);
  if (!levelNum && payload.level) {
    const m = String(payload.level).match(/Level\s*(\d+)/i);
    levelNum = m ? Number(m[1]) : 1;
  }
  if (!levelNum) levelNum = 1;

  let trialId = Number(payload.trialNumber || payload.trialId || 1);
  if (isNaN(trialId) && payload.trialId) {
    const tm = String(payload.trialId).match(/T(\d+)/i);
    trialId = tm ? Number(tm[1]) : 1;
  }
  if (!trialId || isNaN(trialId)) trialId = 1;

  if (cleanId.length < 4) {
    return { ok: false, error: "Valid Student ID is required." };
  }

  const ss = SpreadsheetApp.openById(SS_ID);
  const todayStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");
  const nowStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
  const shortNowStr = Utilities.formatDate(new Date(), TIMEZONE, "ddMMMyy-HH:mm:ss");

  // Enforce 1 attempt per trial per day
  const existing = readAllGameRecords_(ss);
  const duplicateToday = existing.some(function(r) {
    const sameUser = (r.studentId === cleanId || r.shortCode === shortCode);
    return sameUser &&
           r.gameCode === code &&
           r.levelNum === levelNum &&
           r.trialId === trialId &&
           r.dateStr === todayStr;
  });

  if (duplicateToday) {
    return {
      ok: false,
      locked: true,
      error: "L" + levelNum + "-T" + trialId + " is already completed today (" + todayStr + ")."
    };
  }

  // Save attached voice recording privately to Google Drive folder if included
  let audioFileId = "";
  if (payload.audioBase64) {
    const audioRes = saveAudioBlobToDrive_(payload);
    if (audioRes.ok) {
      audioFileId = audioRes.fileId;
      saveVoiceRecording(payload);
    }
  }

  const userLookup = lookupUserById(cleanId);
  const playerName = payload.name || (userLookup.user ? userLookup.user.name : shortCode);
  const playerSchool = payload.school || (userLookup.user ? userLookup.user.school : "PUPS Anjalam Melur");
  const playerWhatsapp = payload.whatsapp || (userLookup.user ? userLookup.user.whatsapp : "");

  const levelLabel = payload.levelLabel || payload.level || ("Level" + levelNum + "-" + code + "-4." + levelNum);
  const levelScore = String(payload.levelScore || "0/4-0%");
  const levelTime = String(payload.levelTime || payload.usedTime || "00:00:00");
  const totalScore = String(payload.totalScore || payload.score || levelScore);
  const totTime = String(payload.totTime || payload.totalUsedTime || levelTime);

  // Build 30-column row matching GameRecords (A..AD)
  const row = new Array(30).fill("");
  row[0] = nowStr;           // A: Timestamp
  row[1] = code;             // B: GameCode
  row[2] = cleanId;          // C: StudentId (15-char DB ID)
  row[3] = playerName;       // D: Name
  row[4] = playerSchool;     // E: School
  row[5] = playerWhatsapp;   // F: Whatsapp
  row[6] = levelLabel;       // G: Level
  row[7] = trialId;          // H: TrialId
  row[8] = levelScore;       // I: LevelScore
  row[9] = levelTime;        // J: LevelTime
  row[10] = totalScore;      // K: Score
  row[11] = totTime;         // L: TotTime

  // Populate Level{N}Score & Level{N}Time in columns M..AB (index 12..27)
  if (levelNum >= 1 && levelNum <= 8) {
    const scoreColIdx = 12 + (levelNum - 1) * 2;
    const timeColIdx = scoreColIdx + 1;
    row[scoreColIdx] = levelScore;
    row[timeColIdx] = levelTime;
  }

  row[28] = shortCode;       // AC: ShortCode (4-char display code)
  row[29] = audioFileId;     // AD: PrivateAudioFileId

  let recSheet = ss.getSheetByName("GameRecords");
  if (!recSheet) {
    recSheet = ss.insertSheet("GameRecords");
    recSheet.appendRow([
      "Timestamp", "GameCode", "StudentId", "Name", "School", "Whatsapp",
      "Level", "TrialId", "LevelScore", "LevelTime", "Score", "TotTime",
      "Level1Score", "Level1Time", "Level2Score", "Level2Time",
      "Level3Score", "Level3Time", "Level4Score", "Level4Time",
      "Level5Score", "Level5Time", "Level6Score", "Level6Time",
      "Level7Score", "Level7Time", "Level8Score", "Level8Time",
      "ShortCode", "PrivateAudioFileId"
    ]);
  }
  recSheet.appendRow(row);

  // Append summary to GameData if that tab exists
  const gdSheet = ss.getSheetByName("GameData");
  if (gdSheet) {
    gdSheet.appendRow([
      shortNowStr,
      code,
      cleanId,
      playerName,
      levelNum === 1 ? levelScore : "0/10-0%",
      levelNum === 1 ? levelTime : "0:00:00",
      levelNum === 2 ? levelScore : "0/10-0%",
      levelNum === 2 ? levelTime : "0:00:00",
      totalScore,
      trialId
    ]);
  }

  return {
    ok: true,
    saved: true,
    audioFileId: audioFileId,
    dashboard: getStudentDashboardData(cleanId, code)
  };
}

/**
 * Helper: Builds map of StudentId -> User Object from Users sheet
 */
function buildUsersMap_(ss) {
  const map = {};
  const sheet = ss.getSheetByName("Users");
  if (!sheet || sheet.getLastRow() < 2) return map;

  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const sid = String(rows[i][1] || "").trim().toUpperCase();
    if (!sid) continue;
    const name = String(rows[i][5] || rows[i][6] || "").trim();
    const shortCode = String(rows[i][16] || sid.slice(0, 4)).trim().toUpperCase();
    const userObj = {
      studentId: sid,
      shortCode: shortCode,
      userType: String(rows[i][2] || "Student").trim(),
      emisNumber: String(rows[i][3] || "").trim(),
      dob: String(rows[i][4] || "").trim(),
      name: name,
      firstName: String(rows[i][6] || name).trim(),
      lastName: String(rows[i][7] || "").trim(),
      fatherName: String(rows[i][8] || "").trim(),
      motherName: String(rows[i][9] || "").trim(),
      cell: String(rows[i][10] || "").trim(),
      whatsapp: String(rows[i][11] || "").trim(),
      school: String(rows[i][12] || "PUPS Anjalam Melur").trim(),
      place: String(rows[i][13] || "Anjalam Melur").trim(),
      country: String(rows[i][14] || "India").trim()
    };
    map[sid] = userObj;
    if (shortCode && !map[shortCode]) {
      map[shortCode] = userObj;
    }
  }
  return map;
}

/**
 * Helper: Reads and normalizes GameRecords rows from AMelur-LMS-26-27T2
 */
function readAllGameRecords_(ss) {
  const out = [];
  const sheet = ss.getSheetByName("GameRecords");
  if (!sheet || sheet.getLastRow() < 2) return out;

  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const rawTs = r[0];
    const gameCode = String(r[1] || "").trim().toUpperCase();
    const studentId = String(r[2] || "").trim().toUpperCase();
    if (!studentId || !gameCode) continue;

    let dateStr = "";
    let tsStr = "";
    if (rawTs instanceof Date) {
      dateStr = Utilities.formatDate(rawTs, TIMEZONE, "yyyy-MM-dd");
      tsStr = Utilities.formatDate(rawTs, TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    } else {
      tsStr = String(rawTs || "").trim();
      dateStr = tsStr.substring(0, 10);
    }

    const levelLabel = String(r[6] || "").trim();
    const levelMatch = levelLabel.match(/Level\s*(\d+)/i);
    const levelNum = levelMatch ? Number(levelMatch[1]) : 1;
    const trialId = Number(r[7] || 1);

    let levelScore = String(r[8] || "").trim();
    let levelTime = String(r[9] || "").trim();
    let totalScore = String(r[10] || "").trim();
    let totTime = String(r[11] || "").trim();

    if (levelScore === "1" && String(r[9] || "").indexOf("/") !== -1) {
      levelScore = String(r[9] || "").trim();
      levelTime = String(r[10] || "").trim();
      totalScore = String(r[11] || "").trim();
      totTime = String(r[12] || "").trim();
    }

    const shortCode = String(r[28] || studentId.slice(0, 4)).trim().toUpperCase();

    out.push({
      timestamp: tsStr,
      date: dateStr,
      dateStr: dateStr,
      gameCode: gameCode,
      studentId: studentId,
      shortCode: shortCode,
      name: String(r[3] || "").trim(),
      school: String(r[4] || "").trim(),
      whatsapp: String(r[5] || "").trim(),
      level: levelLabel,
      levelLabel: levelLabel,
      levelNum: levelNum,
      trialId: trialId,
      levelScore: levelScore,
      levelTime: levelTime,
      score: totalScore,
      totalScore: totalScore,
      time: totTime,
      totTime: totTime,
      audioFileId: String(r[29] || "").trim()
    });
  }
  return out;
}