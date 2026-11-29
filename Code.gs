const DRIVE_FOLDER_ID = "1hr9EXGweLgDhYTyDwP-MyHJcc6-Ua2Fp";
const RECALL_PASSWORD = "durai";
const RECORDS_SHEET_NAME = "GameRecords";
const AUDIO_SHEET_NAME = "VoiceRecordings";

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || "getDashboard").trim();

    if (action === "getRecallAudio") {
      return jsonOut(handleGetRecallAudio_(params));
    }

    return jsonOut(handleGetDashboard_(params));
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = String(body.action || "saveGameRecord").trim();

    if (action === "saveVoiceRecording") {
      return jsonOut(handleSaveVoiceRecording_(body));
    }

    return jsonOut(handleSaveGameRecord_(body));
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getOrCreateSheet_(name, headers) {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getTargetFolder_(customFolderId) {
  const folderId = String(customFolderId || DRIVE_FOLDER_ID).trim();
  try {
    return DriveApp.getFolderById(folderId);
  } catch (_) {
    return DriveApp.getRootFolder();
  }
}

function saveBase64FileToDrive_(folder, base64Data, mimeType, fileName) {
  if (!base64Data) return { fileId: "", fileUrl: "" };
  const cleanB64 = String(base64Data).replace(/^data:[^;]+;base64,/, "");
  const bytes = Utilities.base64Decode(cleanB64);
  const blob = Utilities.newBlob(bytes, mimeType || "application/octet-stream", fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return {
    fileId: file.getId(),
    fileUrl: file.getUrl()
  };
}

function formatDateTimeParts_(dateObj) {
  const tz = Session.getScriptTimeZone() || "Asia/Kolkata";
  return {
    iso: dateObj.toISOString(),
    dateStr: Utilities.formatDate(dateObj, tz, "dd/MM/yyyy"),
    timeStr: Utilities.formatDate(dateObj, tz, "HH:mm:ss")
  };
}

function formatUsedTime_(seconds) {
  const total = Math.max(0, Math.round(Number(seconds) || 0));
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = total % 60;
  return h + ":" + ("0" + m).slice(-2) + ":" + ("0" + s).slice(-2);
}

function handleSaveGameRecord_(body) {
  const headers = [
    "Timestamp",
    "Date",
    "Time",
    "GameCode",
    "ShortCode",
    "StudentId",
    "StudentName",
    "School",
    "Level",
    "Trial",
    "LevelTag",
    "Score",
    "MaxScore",
    "ElapsedSeconds",
    "UsedTime",
    "SessionId",
    "ScreenshotFileName",
    "ScreenshotFileId",
    "ScreenshotUrl",
    "RecordedAudioJson"
  ];
  const sheet = getOrCreateSheet_(RECORDS_SHEET_NAME, headers);
  const now = new Date();
  const dt = formatDateTimeParts_(now);

  const gameCode = String(body.gameCode || "514").trim();
  const shortCode = String(body.shortCode || body.studentId || body.dbStuId || "").trim().toUpperCase();
  const level = Number(body.level || 1);
  const trial = Number(body.trial || 1);
  const elapsedSeconds = Number(body.elapsedSeconds || 0);
  const usedTime = formatUsedTime_(elapsedSeconds);

  const folder = getTargetFolder_(body.folderId);
  const ssFileName = String(
    body.screenshotFileName ||
    (gameCode + "_L" + level + "_T" + trial + "_" + shortCode + "_" + now.getTime() + ".png")
  ).trim();

  const savedShot = saveBase64FileToDrive_(
    folder,
    body.screenshotBase64 || "",
    "image/png",
    ssFileName
  );

  sheet.appendRow([
    dt.iso,
    dt.dateStr,
    dt.timeStr,
    gameCode,
    shortCode,
    shortCode,
    String(body.studentName || shortCode),
    String(body.school || "PUPS Anjalam Melur"),
    level,
    trial,
    String(body.levelTag || ("Level" + level + "-" + gameCode)),
    Number(body.score || 0),
    Number(body.maxScore || 0),
    elapsedSeconds,
    usedTime,
    String(body.sessionId || ""),
    ssFileName,
    savedShot.fileId,
    savedShot.fileUrl,
    JSON.stringify(body.recordedAudioClips || {})
  ]);

  return {
    ok: true,
    gameCode: gameCode,
    shortCode: shortCode,
    level: level,
    trial: trial,
    date: dt.dateStr,
    time: dt.timeStr,
    usedTime: usedTime,
    screenshotFileId: savedShot.fileId,
    screenshotUrl: savedShot.fileUrl
  };
}

function handleSaveVoiceRecording_(body) {
  const headers = [
    "Timestamp",
    "GameCode",
    "ShortCode",
    "StudentName",
    "Level",
    "Trial",
    "PromptKey",
    "PromptText",
    "FileName",
    "FileId",
    "FileUrl"
  ];
  const sheet = getOrCreateSheet_(AUDIO_SHEET_NAME, headers);
  const now = new Date();
  const gameCode = String(body.gameCode || "514").trim();
  const shortCode = String(body.shortCode || body.dbStuId || "").trim().toUpperCase();
  const level = Number(body.level || 1);
  const trial = Number(body.trial || 1);
  const promptKey = String(body.promptKey || "Q1").trim();
  const fileName = String(
    body.fileName ||
    (gameCode + "_L" + level + "_T" + trial + "_" + shortCode + "_" + promptKey + "_" + now.getTime() + ".webm")
  ).trim();

  const folder = getTargetFolder_(body.folderId);
  const savedAudio = saveBase64FileToDrive_(
    folder,
    body.audioBase64 || "",
    String(body.mimeType || "audio/webm"),
    fileName
  );

  sheet.appendRow([
    now.toISOString(),
    gameCode,
    shortCode,
    String(body.studentName || shortCode),
    level,
    trial,
    promptKey,
    String(body.promptText || ""),
    fileName,
    savedAudio.fileId,
    savedAudio.fileUrl
  ]);

  return {
    ok: true,
    fileName: fileName,
    fileId: savedAudio.fileId,
    fileUrl: savedAudio.fileUrl
  };
}

function handleGetDashboard_(params) {
  const sheet = getSpreadsheet_().getSheetByName(RECORDS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    return { ok: true, records: [] };
  }

  const filterGame = String(params.gameCode || "").trim();
  const filterCode = String(params.shortCode || params.studentId || "").trim().toUpperCase();
  const rows = sheet.getDataRange().getValues();
  const records = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const rowGame = String(r[3] || "").trim();
    const rowCode = String(r[4] || r[5] || "").trim().toUpperCase();

    if (filterGame && rowGame !== filterGame) continue;
    if (filterCode && rowCode !== filterCode) continue;

    records.push({
      timestamp: r[0],
      date: String(r[1] || ""),
      time: String(r[2] || ""),
      gameCode: rowGame,
      shortCode: rowCode,
      studentId: rowCode,
      studentName: String(r[6] || rowCode),
      school: String(r[7] || ""),
      level: Number(r[8] || 1),
      trial: Number(r[9] || 1),
      levelTag: String(r[10] || ""),
      score: Number(r[11] || 0),
      maxScore: Number(r[12] || 0),
      elapsedSeconds: Number(r[13] || 0),
      usedTime: String(r[14] || ""),
      sessionId: String(r[15] || ""),
      screenshotFileName: String(r[16] || ""),
      screenshotFileId: String(r[17] || ""),
      screenshotUrl: String(r[18] || "")
    });
  }

  return { ok: true, records: records };
}

function handleGetRecallAudio_(params) {
  const pwd = String(params.recallPassword || "").trim().toLowerCase();
  const activeEmail = String(Session.getActiveUser().getEmail() || "").trim().toLowerCase();
  const ownerEmail = String(getSpreadsheet_().getOwner() ? getSpreadsheet_().getOwner().getEmail() : "").trim().toLowerCase();
  const isOwnerOrAdmin = activeEmail && ownerEmail && activeEmail === ownerEmail;

  if (pwd !== RECALL_PASSWORD && !isOwnerOrAdmin) {
    return { ok: false, error: "Unauthorized recall request." };
  }

  const sheet = getSpreadsheet_().getSheetByName(AUDIO_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    return { ok: true, items: [] };
  }

  const filterGame = String(params.gameCode || "").trim();
  const filterCode = String(params.shortCode || "").trim().toUpperCase();
  const rows = sheet.getDataRange().getValues();
  const items = [];

  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i];
    const rowGame = String(r[1] || "").trim();
    const rowCode = String(r[2] || "").trim().toUpperCase();

    if (filterGame && rowGame !== filterGame) continue;
    if (filterCode && !isOwnerOrAdmin && rowCode !== filterCode) continue;

    items.push({
      timestamp: r[0],
      gameCode: rowGame,
      shortCode: rowCode,
      studentName: String(r[3] || rowCode),
      level: Number(r[4] || 1),
      trial: Number(r[5] || 1),
      promptKey: String(r[6] || ""),
      promptText: String(r[7] || ""),
      fileName: String(r[8] || ""),
      fileId: String(r[9] || ""),
      fileUrl: String(r[10] || "")
    });
  }

  return { ok: true, items: items };
}
