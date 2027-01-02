// ======================================================
// PART-1: Google Apps Script Backend (Code.gs) — v24
// Date: 2027-01-02 IST
// Multiplication Rocket — 4 Levels x 5 Tables x 3 Trials (1 Submit/Level)
// Rules: 1 OTP = 1 Level | 30 min Login Validity | 30 min Level Play
// ======================================================

const SPREADSHEET_ID    = '1izEb6yJDUFWrtB9z68IYGL4daMnjRkCPXaWsu7PxD2k';
const SHEET_OTP         = 'OTP_Logs';
const SHEET_SCORES      = 'Game_Scores';
const SHEET_LEVELS      = 'Level_Scores';

const OTP_TTL_MS        = 30 * 60 * 1000; // 30 min to login with OTP
const SESSION_TTL_MS    = 30 * 60 * 1000; // 30 min single-level gameplay window
const MAX_LEVELS        = 4;
const TABLES_PER_LEVEL  = 5;
const TRIALS_PER_LEVEL  = 3;

const LEVEL_TIME_LIMITS_SEC = {
  1: 30 * 60,
  2: 30 * 60,
  3: 30 * 60,
  4: 30 * 60
};

const LEVEL_TABLE_RANGES = {
  1: { startTable: 1,  endTable: 5,  label: 'Tables 1–5'   },
  2: { startTable: 6,  endTable: 10, label: 'Tables 6–10'  },
  3: { startTable: 11, endTable: 15, label: 'Tables 11–15' },
  4: { startTable: 16, endTable: 20, label: 'Tables 16–20' }
};

const OTP_HEADERS = [
  'Timestamp', 'Name', 'Email', 'OTP', 'OtpExpiresAt',
  'Status', 'MailStatus', 'SessionToken', 'SessionExpiresAt', 'TrialsCompleted', 'OtpLevel'
];

const TRIAL_HEADERS = [
  'Timestamp', 'Name', 'Email', 'SessionToken', 'Level', 'Trial',
  'TableNum', 'ScorePct', 'UsedTime', 'SessionStatus'
];

const LEVEL_HEADERS = [
  'Timestamp', 'Name', 'Email', 'SessionToken', 'Level', 'TableRange',
  'TrialsInLevel', 'ScorePct', 'TotalUsedTime', 'TimeLimit', 'Submitted', 'Status'
];

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(data.action || '').trim();

    if (action === 'send_otp')      return jsonResponse_(handleSendOtp_(data));
    if (action === 'verify_otp')    return jsonResponse_(handleVerifyOtp_(data));
    if (action === 'check_session') return jsonResponse_(handleCheckSession_(data));
    if (action === 'get_status')    return jsonResponse_(handleGetStatus_(data));
    if (action === 'save_trial')    return jsonResponse_(handleSaveTrial_(data));
    if (action === 'submit_level')  return jsonResponse_(handleSubmitLevel_(data));

    return jsonResponse_({ ok: false, message: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, message: 'Server error: ' + err.message });
  }
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'health') {
    return jsonResponse_({
      ok: true,
      app: 'Multiplication Rocket API v24',
      otpValidityMin: 30,
      levelPlayLimitMin: 30,
      oneOtpPerLevel: true,
      levels: MAX_LEVELS,
      tablesPerLevel: TABLES_PER_LEVEL,
      trialsPerLevel: TRIALS_PER_LEVEL,
      levelTimeLimitsSec: LEVEL_TIME_LIMITS_SEC
    });
  }
  return jsonResponse_({ ok: true, message: 'Multiplication Rocket 4-Level API v24 is running.' });
}

function getOrCreateSheet_(name, headers) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
  }
  return sheet;
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

function normalizeLevel_(val) {
  const n = Number(val);
  return (n >= 1 && n <= MAX_LEVELS) ? n : 0;
}

function getLevelLimitSec_(levelNum) {
  return LEVEL_TIME_LIMITS_SEC[levelNum] || (30 * 60);
}

function handleSendOtp_(data) {
  const name        = String(data.name || '').trim();
  const email       = normalizeEmail_(data.email);
  const targetLevel = normalizeLevel_(data.level || 0);

  if (!name || !isValidEmail_(email)) {
    return { ok: false, message: 'Enter a valid Name and Gmail address.' };
  }

  const otp = String(Math.floor(100000 + Math.random() * 900000));
  const now = new Date();
  const otpExpiresAt = new Date(now.getTime() + OTP_TTL_MS);

  const sheet = getOrCreateSheet_(SHEET_OTP, OTP_HEADERS);
  const rows  = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalizeEmail_(rows[i][2]) === email && String(rows[i][5]) === 'PENDING') {
      sheet.getRange(i + 1, 6).setValue('SUPERSEDED');
    }
  }

  const scopeLabel = targetLevel
    ? `Level ${targetLevel} (${LEVEL_TABLE_RANGES[targetLevel].label})`
    : '1 Selected Level';

  try {
    MailApp.sendEmail({
      to: email,
      subject: 'Multiplication Rocket — Gmail OTP (1 Level / 30 min)',
      body: [
        `Hello ${name},`,
        '',
        `Your OTP for Multiplication Rocket is: ${otp}`,
        `Valid for: 30 minutes to login, and 30 minutes for gameplay.`,
        `Scope: 1 OTP is strictly valid for ${scopeLabel}.`,
        '',
        'Structure: 4 Levels (5 Tables/Level, 3 Trials/Level, 1 Submit/Level)',
        '',
        'Panchayat Union Primary School, Anjalam Melur'
      ].join('\n')
    });
  } catch (err) {
    sheet.appendRow([now, name, email, otp, otpExpiresAt, 'FAILED', 'FAILED: ' + err.message, '', '', 0, targetLevel]);
    return { ok: false, message: 'Could not send email OTP: ' + err.message };
  }

  sheet.appendRow([now, name, email, otp, otpExpiresAt, 'PENDING', 'SENT', '', '', 0, targetLevel]);
  return { ok: true, message: 'OTP sent to your Gmail inbox (valid 30 min for login & 30 min gameplay).' };
}

function handleVerifyOtp_(data) {
  const email    = normalizeEmail_(data.email);
  const inputOtp = String(data.otp || '').trim();

  if (!isValidEmail_(email) || !inputOtp) {
    return { ok: false, message: 'Email and OTP are required.' };
  }

  const sheet = getOrCreateSheet_(SHEET_OTP, OTP_HEADERS);
  const rows  = sheet.getDataRange().getValues();
  const now   = new Date();

  for (let i = rows.length - 1; i >= 1; i--) {
    const rowEmail = normalizeEmail_(rows[i][2]);
    const rowOtp   = String(rows[i][3]).trim();
    const expTime  = new Date(rows[i][4]);
    const status   = String(rows[i][5]);

    if (rowEmail === email && status === 'PENDING') {
      if (isNaN(expTime.getTime()) || now > expTime) {
        sheet.getRange(i + 1, 6).setValue('EXPIRED');
        return { ok: false, message: 'OTP expired (30-min login window). Please request a new OTP.' };
      }
      if (rowOtp !== inputOtp) {
        return { ok: false, message: 'Incorrect OTP. Please try again.' };
      }

      const sessionToken     = Utilities.getUuid();
      const sessionExpiresAt = new Date(now.getTime() + SESSION_TTL_MS);

      sheet.getRange(i + 1, 6).setValue('ACTIVE');
      sheet.getRange(i + 1, 8).setValue(sessionToken);
      sheet.getRange(i + 1, 9).setValue(sessionExpiresAt);
      sheet.getRange(i + 1, 10).setValue(0);

      const playerName = String(rows[i][1] || '');
      const boundLevel = normalizeLevel_(rows[i][10] || 0);
      const progress   = buildSessionProgress_(email, sessionToken);

      return {
        ok: true,
        message: 'OTP verified! Valid for 30 minutes of single-level play.',
        name: playerName,
        email: rowEmail,
        sessionToken: sessionToken,
        boundLevel: boundLevel,
        expiresAt: sessionExpiresAt.getTime(),
        remainingMs: SESSION_TTL_MS,
        maxLevels: MAX_LEVELS,
        tablesPerLevel: TABLES_PER_LEVEL,
        trialsPerLevel: TRIALS_PER_LEVEL,
        levelRanges: LEVEL_TABLE_RANGES,
        levelTimeLimitsSec: LEVEL_TIME_LIMITS_SEC,
        progress: progress,
        levelStats: buildLevelSubmissionStats_()
      };
    }
  }

  return { ok: false, message: 'No active OTP found for this email.' };
}

function findSessionRow_(sheet, email, token) {
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (
      normalizeEmail_(rows[i][2]) === email &&
      String(rows[i][7]).trim() === token
    ) {
      return { rowIndex: i + 1, row: rows[i] };
    }
  }
  return null;
}

function validateActiveSession_(email, token) {
  if (!email || !token) return { ok: false, expired: true, message: 'Missing email or session token.' };

  const otpSheet = getOrCreateSheet_(SHEET_OTP, OTP_HEADERS);
  const found    = findSessionRow_(otpSheet, email, token);
  if (!found) return { ok: false, expired: true, message: 'Session not found.' };

  const status = String(found.row[5]);
  if (status === 'COMPLETED' || status === 'SESSION_EXPIRED') {
    return { ok: false, expired: true, remainingMs: 0, message: 'This OTP has already been used or expired. Request a new OTP.' };
  }

  const expTime = new Date(found.row[8]);
  const now     = new Date();
  if (isNaN(expTime.getTime()) || now > expTime) {
    otpSheet.getRange(found.rowIndex, 6).setValue('SESSION_EXPIRED');
    return { ok: false, expired: true, remainingMs: 0, message: '30-minute OTP session expired. Request a new OTP.' };
  }

  return {
    ok: true,
    expired: false,
    otpSheet: otpSheet,
    rowIndex: found.rowIndex,
    row: found.row,
    name: String(found.row[1] || ''),
    boundLevel: normalizeLevel_(found.row[10] || 0),
    expiresAt: expTime.getTime(),
    remainingMs: expTime.getTime() - now.getTime()
  };
}

function buildSessionProgress_(email, token) {
  const scoreSheet = getOrCreateSheet_(SHEET_SCORES, TRIAL_HEADERS);
  const levelSheet = getOrCreateSheet_(SHEET_LEVELS, LEVEL_HEADERS);

  const scoreRows = scoreSheet.getDataRange().getValues();
  const levelRows = levelSheet.getDataRange().getValues();

  const levels = {};
  for (let l = 1; l <= MAX_LEVELS; l++) {
    const limitSec = getLevelLimitSec_(l);
    levels[l] = {
      level: l,
      tableRange: LEVEL_TABLE_RANGES[l],
      timeLimitSec: limitSec,
      timeLimitHms: formatSecToHms_(limitSec),
      trialsCompleted: 0,
      usedSec: 0,
      submitted: false,
      status: 'PENDING'
    };
  }

  for (let i = 1; i < scoreRows.length; i++) {
    if (normalizeEmail_(scoreRows[i][2]) !== email) continue;
    if (String(scoreRows[i][3]).trim() !== token) continue;
    const lvl = normalizeLevel_(scoreRows[i][4]);
    if (!lvl) continue;
    levels[lvl].trialsCompleted++;
    levels[lvl].usedSec += parseHmsToSec_(scoreRows[i][8]);
  }

  for (let i = 1; i < levelRows.length; i++) {
    if (normalizeEmail_(levelRows[i][2]) !== email) continue;
    if (String(levelRows[i][3]).trim() !== token) continue;
    const lvl = normalizeLevel_(levelRows[i][4]);
    if (!lvl) continue;
    const submittedFlag = String(levelRows[i][10]).toUpperCase() === 'YES' || String(levelRows[i][11]).toUpperCase() === 'SUBMITTED';
    if (submittedFlag) {
      levels[lvl].submitted = true;
      levels[lvl].status = 'SUBMITTED';
    } else if (levels[lvl].trialsCompleted > 0) {
      levels[lvl].status = 'IN_PROGRESS';
    }
  }

  return levels;
}

function buildLevelSubmissionStats_() {
  const levelSheet = getOrCreateSheet_(SHEET_LEVELS, LEVEL_HEADERS);
  const rows = levelSheet.getDataRange().getValues();

  const usersByLevel = { 1: {}, 2: {}, 3: {}, 4: {} };
  const timesByLevel = { 1: [], 2: [], 3: [], 4: [] };

  for (let i = 1; i < rows.length; i++) {
    const email = normalizeEmail_(rows[i][2]);
    const lvl   = normalizeLevel_(rows[i][4]);
    const submittedFlag = String(rows[i][10]).toUpperCase() === 'YES' || String(rows[i][11]).toUpperCase() === 'SUBMITTED';
    if (!lvl || !submittedFlag) continue;

    if (email) usersByLevel[lvl][email] = true;
    const sec = parseHmsToSec_(rows[i][8]);
    if (Number.isFinite(sec) && sec >= 0) timesByLevel[lvl].push(sec);
  }

  const stats = {};
  for (let l = 1; l <= MAX_LEVELS; l++) {
    const times = timesByLevel[l];
    const count = times.length;
    stats[l] = {
      usersCount: Object.keys(usersByLevel[l]).length,
      submissionsCount: count,
      avgSec: count ? Math.round(times.reduce((a, b) => a + b, 0) / count) : null,
      minSec: count ? Math.min.apply(null, times) : null,
      maxSec: count ? Math.max.apply(null, times) : null
    };
  }
  return stats;
}

function handleCheckSession_(data) {
  const email = normalizeEmail_(data.email);
  const token = String(data.sessionToken || '').trim();
  const sess  = validateActiveSession_(email, token);
  if (!sess.ok) return sess;

  return {
    ok: true,
    expired: false,
    name: sess.name,
    boundLevel: sess.boundLevel,
    expiresAt: sess.expiresAt,
    remainingMs: sess.remainingMs,
    progress: buildSessionProgress_(email, token),
    levelStats: buildLevelSubmissionStats_()
  };
}

function handleGetStatus_(data) {
  const email = normalizeEmail_(data.email);
  const token = String(data.sessionToken || '').trim();
  const sess  = validateActiveSession_(email, token);
  if (!sess.ok) return sess;

  return {
    ok: true,
    name: sess.name,
    boundLevel: sess.boundLevel,
    remainingMs: sess.remainingMs,
    levelRanges: LEVEL_TABLE_RANGES,
    levelTimeLimitsSec: LEVEL_TIME_LIMITS_SEC,
    progress: buildSessionProgress_(email, token),
    levelStats: buildLevelSubmissionStats_()
  };
}

function upsertLevelRecord_(sheet, payload) {
  const rows = sheet.getDataRange().getValues();
  const now  = new Date();

  for (let i = rows.length - 1; i >= 1; i--) {
    if (
      normalizeEmail_(rows[i][2]) === payload.email &&
      String(rows[i][3]).trim() === payload.sessionToken &&
      Number(rows[i][4]) === payload.level
    ) {
      const r = i + 1;
      sheet.getRange(r, 1).setValue(now);
      sheet.getRange(r, 7).setValue(`${payload.trialsInLevel}/${TRIALS_PER_LEVEL}`);
      sheet.getRange(r, 8).setValue(payload.scorePct);
      sheet.getRange(r, 9).setValue(formatSecToHms_(payload.totalUsedSec));
      sheet.getRange(r, 10).setValue(formatSecToHms_(getLevelLimitSec_(payload.level)));
      sheet.getRange(r, 11).setValue(payload.submitted ? 'YES' : 'NO');
      sheet.getRange(r, 12).setValue(payload.status);
      return;
    }
  }

  sheet.appendRow([
    now,
    payload.name,
    payload.email,
    payload.sessionToken,
    payload.level,
    LEVEL_TABLE_RANGES[payload.level].label,
    `${payload.trialsInLevel}/${TRIALS_PER_LEVEL}`,
    payload.scorePct,
    formatSecToHms_(payload.totalUsedSec),
    formatSecToHms_(getLevelLimitSec_(payload.level)),
    payload.submitted ? 'YES' : 'NO',
    payload.status
  ]);
}

function handleSaveTrial_(data) {
  const email = normalizeEmail_(data.email);
  const token = String(data.sessionToken || '').trim();
  const sess  = validateActiveSession_(email, token);
  if (!sess.ok) return sess;

  const levelNum = normalizeLevel_(data.level);
  if (!levelNum) return { ok: false, message: 'Invalid level (must be 1–4).' };

  if (sess.boundLevel && sess.boundLevel !== levelNum) {
    return {
      ok: false,
      locked: true,
      message: `This OTP is locked to Level ${sess.boundLevel}. Request a new OTP for Level ${levelNum}.`
    };
  }
  if (!sess.boundLevel) {
    sess.otpSheet.getRange(sess.rowIndex, 11).setValue(levelNum);
  }

  const progress = buildSessionProgress_(email, token);
  const lvlInfo  = progress[levelNum];

  if (lvlInfo.submitted) {
    return { ok: false, locked: true, message: `Level ${levelNum} is already submitted (1 submit per level).` };
  }
  if (lvlInfo.trialsCompleted >= TRIALS_PER_LEVEL) {
    return { ok: false, message: `All 3 trials for Level ${levelNum} are already recorded. Submit Level ${levelNum}.` };
  }
  if (!data.isPerfect) {
    return { ok: false, message: 'Trial must achieve 100% before saving.' };
  }

  const range    = LEVEL_TABLE_RANGES[levelNum];
  const tableNum = Number(data.tableNum || 0);
  if (tableNum < range.startTable || tableNum > range.endTable) {
    return { ok: false, message: `Level ${levelNum} only allows ${range.label} (received Table ${tableNum}).` };
  }

  const limitSec  = getLevelLimitSec_(levelNum);
  const usedSec   = Math.min(limitSec, Math.max(0, parseHmsToSec_(data.usedTime)));
  const nextTrial = lvlInfo.trialsCompleted + 1;

  const scoreSheet = getOrCreateSheet_(SHEET_SCORES, TRIAL_HEADERS);
  scoreSheet.appendRow([
    new Date(),
    data.name || sess.name,
    email,
    token,
    levelNum,
    nextTrial,
    tableNum,
    100,
    formatSecToHms_(usedSec),
    'ACTIVE'
  ]);

  const updatedProgress = buildSessionProgress_(email, token);
  const updatedLvl = updatedProgress[levelNum];

  const levelSheet = getOrCreateSheet_(SHEET_LEVELS, LEVEL_HEADERS);
  upsertLevelRecord_(levelSheet, {
    name: data.name || sess.name,
    email: email,
    sessionToken: token,
    level: levelNum,
    trialsInLevel: updatedLvl.trialsCompleted,
    scorePct: 100,
    totalUsedSec: updatedLvl.usedSec,
    submitted: false,
    status: updatedLvl.trialsCompleted >= TRIALS_PER_LEVEL ? 'READY_TO_SUBMIT' : 'IN_PROGRESS'
  });

  sess.otpSheet.getRange(sess.rowIndex, 10).setValue(updatedLvl.trialsCompleted);

  return {
    ok: true,
    level: levelNum,
    trial: nextTrial,
    trialsInLevel: updatedLvl.trialsCompleted,
    trialsPerLevel: TRIALS_PER_LEVEL,
    readyToSubmit: updatedLvl.trialsCompleted >= TRIALS_PER_LEVEL,
    boundLevel: levelNum,
    progress: updatedProgress,
    levelStats: buildLevelSubmissionStats_(),
    message: `Level ${levelNum} — Trial ${nextTrial}/${TRIALS_PER_LEVEL} saved.`
  };
}

function handleSubmitLevel_(data) {
  const email = normalizeEmail_(data.email);
  const token = String(data.sessionToken || '').trim();
  const sess  = validateActiveSession_(email, token);
  if (!sess.ok) return sess;

  const levelNum = normalizeLevel_(data.level);
  if (!levelNum) return { ok: false, message: 'Invalid level (must be 1–4).' };

  if (sess.boundLevel && sess.boundLevel !== levelNum) {
    return {
      ok: false,
      locked: true,
      message: `This OTP is locked to Level ${sess.boundLevel}. Request a new OTP for Level ${levelNum}.`
    };
  }

  const progress = buildSessionProgress_(email, token);
  const lvlInfo  = progress[levelNum];

  if (lvlInfo.submitted) {
    return { ok: false, locked: true, message: `Level ${levelNum} has already been submitted.` };
  }
  if (lvlInfo.trialsCompleted < TRIALS_PER_LEVEL) {
    return {
      ok: false,
      message: `Complete all ${TRIALS_PER_LEVEL} trials in Level ${levelNum} before submitting (${lvlInfo.trialsCompleted}/${TRIALS_PER_LEVEL} done).`
    };
  }

  const limitSec = getLevelLimitSec_(levelNum);
  const clientSec = parseHmsToSec_(data.usedTime);
  const totalUsedSec = Math.min(limitSec, Math.max(lvlInfo.usedSec, clientSec));

  const levelSheet = getOrCreateSheet_(SHEET_LEVELS, LEVEL_HEADERS);
  upsertLevelRecord_(levelSheet, {
    name: data.name || sess.name,
    email: email,
    sessionToken: token,
    level: levelNum,
    trialsInLevel: lvlInfo.trialsCompleted,
    scorePct: 100,
    totalUsedSec: totalUsedSec,
    submitted: true,
    status: 'SUBMITTED'
  });

  sess.otpSheet.getRange(sess.rowIndex, 6).setValue('COMPLETED');

  const updatedProgress = buildSessionProgress_(email, token);

  return {
    ok: true,
    level: levelNum,
    submitted: true,
    otpCompleted: true,
    progress: updatedProgress,
    levelStats: buildLevelSubmissionStats_(),
    message: `Level ${levelNum} submitted! Request a new OTP for your next level.`
  };
}

function parseHmsToSec_(hms) {
  const str = String(hms || '').trim();
  const colonHmsMatch = str.match(/^(\d+):(\d{2}):(\d{2})$/);
  if (colonHmsMatch) {
    return Number(colonHmsMatch[1]) * 3600 + Number(colonHmsMatch[2]) * 60 + Number(colonHmsMatch[3]);
  }
  const hmsMatch = str.match(/^(\d+)h:(\d+)m:(\d+)s$/);
  if (hmsMatch) {
    return Number(hmsMatch[1]) * 3600 + Number(hmsMatch[2]) * 60 + Number(hmsMatch[3]);
  }
  const mmssMatch = str.match(/^(\d+):(\d{2})$/);
  if (mmssMatch) {
    return Number(mmssMatch[1]) * 60 + Number(mmssMatch[2]);
  }
  const num = Number(str);
  return isFinite(num) && num >= 0 ? Math.floor(num) : 0;
}

function formatSecToHms_(sec) {
  const sTotal = Math.max(0, Math.floor(Number(sec) || 0));
  const h = String(Math.floor(sTotal / 3600)).padStart(2, '0');
  const m = String(Math.floor((sTotal % 3600) / 60)).padStart(2, '0');
  const s = String(sTotal % 60).padStart(2, '0');
  return `${h}:${m}:${s}`;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function authorizeMail() {
  MailApp.getRemainingDailyQuota();
}
