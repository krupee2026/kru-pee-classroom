/**
 * ห้องเรียนออนไลน์ครูพี — AI Smart Classroom (Backend: Google Apps Script)
 * เวอร์ชัน: Production-Ready 2-Way Sync (Google Sheets + Google Drive)
 *
 * วิธีติดตั้ง:
 * 1. สร้าง Google Sheets ใหม่ -> เมนู ส่วนขยาย (Extensions) -> Apps Script
 * 2. วางโค้ดนี้ทั้งหมดแทนที่โค้ดเดิม แล้วกดบันทึก (Ctrl+S)
 * 3. กด ทำให้ใช้งานได้ (Deploy) -> การทำให้ใช้งานได้รายการใหม่ (New deployment)
 * 4. เลือกประเภท: เว็บแอป (Web app)
 *    - ดำเนินการในฐานะ (Execute as): ฉัน (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง (Who has access): ทุกคน (Anyone)
 * 5. กด ทำให้ใช้งานได้ และคัดลอก Web App URL ไปวางในแท็บ 4 ของหน้าหลังบ้านครูพี
 */

var SHEET_SCHEMAS = {
  Students: ['StudentId', 'ClassRoom', 'StudentNo', 'StudentName', 'Passcode'],
  Timetable: ['PeriodId', 'ClassRoom', 'DayIndex', 'PeriodNo', 'TimeRange', 'Subject', 'Topic', 'Homework', 'Materials'],
  Lessons: ['LessonId', 'ClassRoom', 'Subject', 'HourNo', 'Duration', 'Title', 'Status', 'DueDate', 'MinStudySec', 'DataJSON'],
  Announcements: ['Key', 'Value', 'UpdatedAt'],
  Student_Progress: ['StudentId', 'LessonId', 'Timestamp', 'StudentName', 'StudentNo', 'ClassRoom', 'LessonTitle', 'PreTestScore', 'PostTestScore', 'ProgressPct', 'QuizPassed', 'StateJSON'],
  Submissions: ['StudentId', 'LessonId', 'Timestamp', 'StudentName', 'StudentNo', 'ClassRoom', 'AnswerText', 'FileUrl', 'DriveFileId', 'IsLate', 'TeacherStars', 'TeacherFeedback'],
  Certificates: ['CertId', 'IssuedAt', 'StudentId', 'StudentName', 'StudentNo', 'ClassRoom', 'LessonId', 'LessonTitle'],
  Questions_QA: ['QuestionId', 'Timestamp', 'StudentId', 'StudentName', 'ClassRoom', 'LessonId', 'QuestionText', 'TeacherReply', 'RepliedAt', 'IsPublic']
};

var DRIVE_FOLDER_NAME = 'KruPee_Student_Submissions';
var DEFAULT_ADMIN_PIN = '1234';

/**
 * ส่งคืน JSON Response มาตรฐานเสมอ
 */
function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * ป้องกัน Formula Injection ใน Google Sheets
 */
function sanitizeCell(val) {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'boolean') return val;
  var s = String(val);
  if (/^[\t\r\n]*[=+\-@]/.test(s)) {
    return "'" + s;
  }
  return s;
}

/**
 * แปลงค่าจากเซลล์เป็นข้อความที่ปลอดภัยและไม่เพี้ยนรูปแบบวันที่
 */
function cellToStr(val) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd');
  }
  return String(val);
}

/**
 * เวลาปัจจุบันในรูปแบบ ISO พร้อมโซนเวลาไทย (+07:00)
 */
function nowIso() {
  return Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ss'+07:00'");
}

/**
 * ตรวจสอบว่าเลยกำหนดส่งงานหรือยัง (ตัดรอบ 23:59:59 น. เวลาไทย UTC+7)
 */
function isLateThailand(dueDateStr) {
  var d = String(dueDateStr || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return false;
  var cutoffMs = new Date(d + 'T23:59:59+07:00').getTime();
  if (isNaN(cutoffMs)) return false;
  return Date.now() > cutoffMs;
}

/**
 * สร้างหรือตรวจเช็กชีตทั้ง 8 แท็บอัตโนมัติ
 */
function ensureSheets(ss) {
  var names = Object.keys(SHEET_SCHEMAS);
  for (var i = 0; i < names.length; i++) {
    var name = names[i];
    var headers = SHEET_SCHEMAS[name];
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  }
}

/**
 * อ่านข้อมูลทั้งหมดในชีตเป็นอาร์เรย์ของ Object ตาม Header
 */
function readSheetObjects(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var headers = SHEET_SCHEMAS[sheetName];
  var lastRow = sheet.getLastRow();
  var values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  var displayValues = sheet.getRange(2, 1, lastRow - 1, headers.length).getDisplayValues();
  var out = [];
  for (var r = 0; r < values.length; r++) {
    var row = values[r];
    var disp = displayValues[r];
    var obj = { _row: r + 2 };
    var hasAny = false;
    for (var c = 0; c < headers.length; c++) {
      var h = headers[c];
      var v = row[c];
      if (v !== '' && v !== null && v !== undefined) hasAny = true;
      if (h === 'DueDate') {
        obj[h] = cellToStr(v);
      } else if (h === 'Passcode' || h === 'StudentId' || h === 'LessonId' || h === 'CertId' || h === 'QuestionId' || h === 'PeriodId' || h === 'TimeRange') {
        obj[h] = disp[c] !== undefined ? String(disp[c]) : cellToStr(v);
      } else if (v instanceof Date) {
        obj[h] = Utilities.formatDate(v, 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ss'+07:00'");
      } else {
        obj[h] = v === null || v === undefined ? '' : v;
      }
    }
    if (hasAny) out.push(obj);
  }
  return out;
}

/**
 * เขียนข้อมูลทับทั้งชีต (ใช้สำหรับตารางหลักที่ครูเผยแพร่)
 */
function rewriteSheet(ss, sheetName, rowsMatrix, textColIndexes) {
  var sheet = ss.getSheetByName(sheetName);
  var headers = SHEET_SCHEMAS[sheetName];
  var maxRows = sheet.getMaxRows();
  if (maxRows > 1) {
    sheet.getRange(2, 1, maxRows - 1, headers.length).clearContent();
  }
  if (!rowsMatrix || rowsMatrix.length === 0) return;

  var sanitized = [];
  for (var r = 0; r < rowsMatrix.length; r++) {
    var line = [];
    for (var c = 0; c < headers.length; c++) {
      line.push(sanitizeCell(rowsMatrix[r][c]));
    }
    sanitized.push(line);
  }

  var targetRange = sheet.getRange(2, 1, sanitized.length, headers.length);
  if (textColIndexes && textColIndexes.length > 0) {
    for (var t = 0; t < textColIndexes.length; t++) {
      var colIdx = textColIndexes[t];
      sheet.getRange(2, colIdx, sanitized.length, 1).setNumberFormat('@');
    }
  }
  targetRange.setValues(sanitized);
}

/**
 * ดึงค่า Announcements เป็น Key-Value Map
 */
function getAnnouncementsMap(ss) {
  var rows = readSheetObjects(ss, 'Announcements');
  var map = {
    announcement: '',
    passcodeRequired: false,
    updatedAt: ''
  };
  for (var i = 0; i < rows.length; i++) {
    var k = String(rows[i].Key || '').trim();
    var v = String(rows[i].Value || '');
    if (k === 'passcodeRequired') {
      map.passcodeRequired = (v.toLowerCase() === 'true');
    } else if (k) {
      map[k] = v;
    }
    if (rows[i].UpdatedAt) {
      map.updatedAt = String(rows[i].UpdatedAt);
    }
  }
  return map;
}

/**
 * อ่านและตรวจสอบรหัส PIN ของครูจาก PropertiesService
 */
function getAdminPin() {
  var props = PropertiesService.getScriptProperties();
  return String(props.getProperty('ADMIN_PIN') || DEFAULT_ADMIN_PIN);
}

function verifyAdminPin(pin) {
  return String(pin || '').trim() === getAdminPin();
}

/**
 * ตรวจสอบตัวตนนักเรียน (รวมโหมดบังคับ Passcode)
 */
function verifyStudentAuth(ss, studentId, passcode) {
  var id = String(studentId || '').trim();
  if (!id) {
    return { ok: false, code: 'MISSING_ID', message: 'กรุณาระบุรหัสประจำตัวนักเรียน' };
  }
  var students = readSheetObjects(ss, 'Students');
  var found = null;
  for (var i = 0; i < students.length; i++) {
    if (String(students[i].StudentId || '').trim() === id) {
      found = students[i];
      break;
    }
  }
  if (!found) {
    return { ok: false, code: 'STUDENT_NOT_FOUND', message: 'ไม่พบรายชื่อนักเรียนในระบบ' };
  }
  var settings = getAnnouncementsMap(ss);
  if (settings.passcodeRequired) {
    var expected = String(found.Passcode || '').trim();
    if (!expected) {
      return { ok: false, code: 'NO_PASSCODE', message: 'ยังไม่ได้ตั้งรหัส โปรดติดต่อครูพี' };
    }
    if (String(passcode || '').trim() !== expected) {
      return { ok: false, code: 'INVALID_PASSCODE', message: 'รหัสยืนยันตัวตนไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง' };
    }
  }
  return { ok: true, student: found };
}

/**
 * แปลงแถวจากชีต Lessons เป็น Object สมบูรณ์
 */
function hydrateLessonRow(row) {
  var parsed = {};
  try {
    if (row.DataJSON) parsed = JSON.parse(String(row.DataJSON));
  } catch (_) {
    parsed = {};
  }
  return {
    lessonId: String(row.LessonId || ''),
    classRoom: String(row.ClassRoom || 'ทุกชั้น'),
    subject: String(row.Subject || ''),
    hourNo: Number(row.HourNo) || 1,
    duration: String(row.Duration || ''),
    title: String(row.Title || ''),
    status: String(row.Status || 'Published'),
    dueDate: String(row.DueDate || ''),
    minStudySec: Number(row.MinStudySec) || 0,
    objectives: Array.isArray(parsed.objectives) ? parsed.objectives : [],
    content: String(parsed.content || ''),
    keyTakeaways: String(parsed.keyTakeaways || ''),
    mediaUrl: String(parsed.mediaUrl || ''),
    worksheetUrl: String(parsed.worksheetUrl || ''),
    enablePreTest: Boolean(parsed.enablePreTest),
    enableSubmission: parsed.enableSubmission !== false,
    passScore: Number(parsed.passScore) > 0 ? Number(parsed.passScore) : 70,
    questions: Array.isArray(parsed.questions) ? parsed.questions : []
  };
}

/**
 * ลบ property ภายใน (_row) ก่อนส่งออกเป็น JSON
 */
function stripInternal(obj) {
  var copy = {};
  var keys = Object.keys(obj);
  for (var i = 0; i < keys.length; i++) {
    if (keys[i] !== '_row') copy[keys[i]] = obj[keys[i]];
  }
  return copy;
}

/**
 * HTTP GET: เฉพาะข้อมูลสาธารณะ (ไม่ส่ง Passcode และไม่ส่งบทเรียน Draft)
 */
function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'get_all';

    if (action === 'ping') {
      return jsonOut({
        status: 'ok',
        message: 'เชื่อมต่อห้องเรียนออนไลน์ครูพีสำเร็จ',
        serverTime: nowIso()
      });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheets(ss);

    if (action === 'verify_cert') {
      var certId = String((e && e.parameter && e.parameter.certId) || '').trim().toUpperCase();
      if (!certId) {
        return jsonOut({ status: 'ok', valid: false, certificate: null });
      }
      var certs = readSheetObjects(ss, 'Certificates');
      var match = null;
      for (var c = 0; c < certs.length; c++) {
        if (String(certs[c].CertId || '').trim().toUpperCase() === certId) {
          match = stripInternal(certs[c]);
          break;
        }
      }
      return jsonOut({ status: 'ok', valid: Boolean(match), certificate: match });
    }

    // default: action === 'get_all'
    var rawStudents = readSheetObjects(ss, 'Students');
    var publicStudents = [];
    for (var s = 0; s < rawStudents.length; s++) {
      publicStudents.push({
        StudentId: String(rawStudents[s].StudentId || ''),
        ClassRoom: String(rawStudents[s].ClassRoom || ''),
        StudentNo: Number(rawStudents[s].StudentNo) || (s + 1),
        StudentName: String(rawStudents[s].StudentName || '')
      });
    }

    var rawTimetable = readSheetObjects(ss, 'Timetable');
    var timetable = [];
    for (var t = 0; t < rawTimetable.length; t++) {
      timetable.push(stripInternal(rawTimetable[t]));
    }

    var rawLessons = readSheetObjects(ss, 'Lessons');
    var publicLessons = [];
    for (var l = 0; l < rawLessons.length; l++) {
      var st = String(rawLessons[l].Status || 'Published');
      if (st !== 'Draft') {
        publicLessons.push(hydrateLessonRow(rawLessons[l]));
      }
    }

    var announcements = getAnnouncementsMap(ss);

    var rawQA = readSheetObjects(ss, 'Questions_QA');
    var publicQuestions = [];
    for (var q = 0; q < rawQA.length; q++) {
      var isPub = rawQA[q].IsPublic === true || String(rawQA[q].IsPublic).toLowerCase() === 'true';
      if (isPub) {
        publicQuestions.push(stripInternal(rawQA[q]));
      }
    }

    return jsonOut({
      status: 'ok',
      students: publicStudents,
      timetable: timetable,
      lessons: publicLessons,
      announcements: announcements,
      publicQuestions: publicQuestions
    });
  } catch (err) {
    return jsonOut({
      status: 'error',
      message: err && err.message ? err.message : 'เกิดข้อผิดพลาดในการอ่านข้อมูล'
    });
  }
}

/**
 * HTTP POST: รับคำสั่งเขียนข้อมูลและยืนยันตัวตน (LockService + try/catch/finally)
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonOut({
      status: 'error',
      message: 'ระบบกำลังบันทึกข้อมูลจำนวนมาก กรุณารอสักครู่แล้วกดลองใหม่อีกครั้ง'
    });
  }

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOut({ status: 'error', message: 'ไม่พบข้อมูลคำขอ (Empty Body)' });
    }

    var body = JSON.parse(e.postData.contents);
    var type = String(body.type || '').trim();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheets(ss);

    // 1) Student Login & Personal Data Fetch
    if (type === 'student_login') {
      var authLogin = verifyStudentAuth(ss, body.studentId, body.passcode);
      if (!authLogin.ok) {
        return jsonOut({ status: 'error', code: authLogin.code, message: authLogin.message });
      }
      var sid = String(authLogin.student.StudentId);

      var allProg = readSheetObjects(ss, 'Student_Progress');
      var myProg = [];
      for (var p = 0; p < allProg.length; p++) {
        if (String(allProg[p].StudentId) === sid) myProg.push(stripInternal(allProg[p]));
      }

      var allSubs = readSheetObjects(ss, 'Submissions');
      var mySubs = [];
      for (var sb = 0; sb < allSubs.length; sb++) {
        if (String(allSubs[sb].StudentId) === sid) mySubs.push(stripInternal(allSubs[sb]));
      }

      var allCerts = readSheetObjects(ss, 'Certificates');
      var myCerts = [];
      for (var ct = 0; ct < allCerts.length; ct++) {
        if (String(allCerts[ct].StudentId) === sid) myCerts.push(stripInternal(allCerts[ct]));
      }

      var allQA = readSheetObjects(ss, 'Questions_QA');
      var myQA = [];
      for (var q = 0; q < allQA.length; q++) {
        var isPub = allQA[q].IsPublic === true || String(allQA[q].IsPublic).toLowerCase() === 'true';
        if (String(allQA[q].StudentId) === sid || isPub) {
          myQA.push(stripInternal(allQA[q]));
        }
      }

      return jsonOut({
        status: 'ok',
        student: {
          StudentId: String(authLogin.student.StudentId),
          ClassRoom: String(authLogin.student.ClassRoom),
          StudentNo: Number(authLogin.student.StudentNo) || 1,
          StudentName: String(authLogin.student.StudentName)
        },
        progress: myProg,
        submissions: mySubs,
        certificates: myCerts,
        myQuestions: myQA
      });
    }

    // 2) Admin Commands (Require Server PIN)
    var adminTypes = {
      get_admin_data: true,
      sync_roster: true,
      sync_timetable: true,
      sync_lessons: true,
      sync_announcements: true,
      teacher_feedback: true,
      reply_question: true,
      change_pin: true
    };

    if (adminTypes[type]) {
      if (!verifyAdminPin(body.adminPin)) {
        return jsonOut({ status: 'error', code: 'INVALID_PIN', message: 'Invalid PIN: รหัส PIN ครูไม่ถูกต้อง' });
      }

      if (type === 'get_admin_data') {
        var stRows = readSheetObjects(ss, 'Students').map(stripInternal);
        var ttRows = readSheetObjects(ss, 'Timetable').map(stripInternal);
        var lsRows = readSheetObjects(ss, 'Lessons').map(hydrateLessonRow);
        var annMap = getAnnouncementsMap(ss);
        var prRows = readSheetObjects(ss, 'Student_Progress').map(stripInternal);
        var subRows = readSheetObjects(ss, 'Submissions').map(stripInternal);
        var certRows = readSheetObjects(ss, 'Certificates').map(stripInternal);
        var qaRows = readSheetObjects(ss, 'Questions_QA').map(stripInternal);
        return jsonOut({
          status: 'ok',
          students: stRows,
          timetable: ttRows,
          lessons: lsRows,
          announcements: annMap,
          progress: prRows,
          submissions: subRows,
          certificates: certRows,
          questions: qaRows
        });
      }

      if (type === 'sync_roster') {
        var incomingStudents = Array.isArray(body.students) ? body.students : [];
        var usedIds = {};
        var seq = 1;
        var normalizedStudents = [];
        var matrixS = [];
        for (var i = 0; i < incomingStudents.length; i++) {
          var itemS = incomingStudents[i] || {};
          var stuId = String(itemS.StudentId || '').trim();
          while (!stuId || usedIds[stuId]) {
            stuId = 'STU-' + ('000' + seq).slice(-3);
            seq++;
          }
          usedIds[stuId] = true;
          var cls = String(itemS.ClassRoom || '').trim();
          var no = Number(itemS.StudentNo) || (i + 1);
          var nm = String(itemS.StudentName || '').trim();
          var pc = String(itemS.Passcode || '').trim();
          if (!nm || !cls) continue;
          normalizedStudents.push({
            StudentId: stuId,
            ClassRoom: cls,
            StudentNo: no,
            StudentName: nm,
            Passcode: pc
          });
          matrixS.push([stuId, cls, no, nm, pc]);
        }
        rewriteSheet(ss, 'Students', matrixS, [1, 2, 5]);
        return jsonOut({ status: 'ok', count: matrixS.length, students: normalizedStudents });
      }

      if (type === 'sync_timetable') {
        var incomingTT = Array.isArray(body.timetable) ? body.timetable : [];
        var matrixT = [];
        for (var ti = 0; ti < incomingTT.length; ti++) {
          var p = incomingTT[ti] || {};
          matrixT.push([
            String(p.PeriodId || ('TT-' + (ti + 1))),
            String(p.ClassRoom || 'ทุกชั้น'),
            Number(p.DayIndex) || 1,
            Number(p.PeriodNo) || 1,
            String(p.TimeRange || ''),
            String(p.Subject || ''),
            String(p.Topic || ''),
            String(p.Homework || ''),
            String(p.Materials || '')
          ]);
        }
        rewriteSheet(ss, 'Timetable', matrixT, [1, 2, 5]);
        return jsonOut({ status: 'ok', count: matrixT.length });
      }

      if (type === 'sync_lessons') {
        var incomingL = Array.isArray(body.lessons) ? body.lessons : [];
        var matrixL = [];
        for (var li = 0; li < incomingL.length; li++) {
          var lsn = incomingL[li] || {};
          var dataJson = JSON.stringify({
            objectives: Array.isArray(lsn.objectives) ? lsn.objectives : [],
            content: String(lsn.content || ''),
            keyTakeaways: String(lsn.keyTakeaways || ''),
            mediaUrl: String(lsn.mediaUrl || ''),
            worksheetUrl: String(lsn.worksheetUrl || ''),
            enablePreTest: Boolean(lsn.enablePreTest),
            enableSubmission: lsn.enableSubmission !== false,
            passScore: Number(lsn.passScore) > 0 ? Number(lsn.passScore) : 70,
            questions: Array.isArray(lsn.questions) ? lsn.questions : []
          });
          matrixL.push([
            String(lsn.lessonId || ('LSN-' + (li + 1))),
            String(lsn.classRoom || 'ทุกชั้น'),
            String(lsn.subject || ''),
            Number(lsn.hourNo) || 1,
            String(lsn.duration || ''),
            String(lsn.title || ''),
            String(lsn.status || 'Published'),
            String(lsn.dueDate || ''),
            Number(lsn.minStudySec) || 0,
            dataJson
          ]);
        }
        rewriteSheet(ss, 'Lessons', matrixL, [1, 2, 8]);
        return jsonOut({ status: 'ok', count: matrixL.length });
      }

      if (type === 'sync_announcements') {
        var ann = body.announcements || {};
        var ts = nowIso();
        var annSheet = ss.getSheetByName('Announcements');
        var existingAnn = readSheetObjects(ss, 'Announcements');
        var keys = Object.keys(ann);
        for (var ak = 0; ak < keys.length; ak++) {
          var key = String(keys[ak]);
          var val = String(ann[key] === undefined || ann[key] === null ? '' : ann[key]);
          var foundRow = -1;
          for (var ar = 0; ar < existingAnn.length; ar++) {
            if (String(existingAnn[ar].Key) === key) {
              foundRow = existingAnn[ar]._row;
              break;
            }
          }
          var rowData = [sanitizeCell(key), sanitizeCell(val), ts];
          if (foundRow > 0) {
            annSheet.getRange(foundRow, 1, 1, 3).setValues([rowData]);
          } else {
            annSheet.appendRow(rowData);
          }
        }
        return jsonOut({ status: 'ok', updatedAt: ts });
      }

      if (type === 'teacher_feedback') {
        var fStudentId = String(body.studentId || '').trim();
        var fLessonId = String(body.lessonId || '').trim();
        var stars = Math.max(0, Math.min(5, Number(body.stars) || 0));
        var feedback = String(body.feedback || '');
        var subSheet = ss.getSheetByName('Submissions');
        var subs = readSheetObjects(ss, 'Submissions');
        var targetRow = -1;
        for (var si = 0; si < subs.length; si++) {
          if (String(subs[si].StudentId) === fStudentId && String(subs[si].LessonId) === fLessonId) {
            targetRow = subs[si]._row;
            break;
          }
        }
        if (targetRow < 0) {
          var stListF = readSheetObjects(ss, 'Students');
          var stuF = null;
          for (var sf = 0; sf < stListF.length; sf++) {
            if (String(stListF[sf].StudentId) === fStudentId) {
              stuF = stListF[sf];
              break;
            }
          }
          if (!stuF) {
            return jsonOut({ status: 'error', message: 'ไม่พบข้อมูลนักเรียนคนนี้ในระบบ' });
          }
          subSheet.appendRow([
            sanitizeCell(fStudentId),
            sanitizeCell(fLessonId),
            nowIso(),
            sanitizeCell(stuF.StudentName),
            Number(stuF.StudentNo) || 1,
            sanitizeCell(stuF.ClassRoom),
            '',
            '',
            '',
            false,
            stars,
            sanitizeCell(feedback)
          ]);
        } else {
          subSheet.getRange(targetRow, 11, 1, 2).setValues([[stars, sanitizeCell(feedback)]]);
        }
        return jsonOut({ status: 'ok', stars: stars, feedback: feedback });
      }

      if (type === 'reply_question') {
        var qId = String(body.questionId || '').trim();
        var replyText = String(body.reply || '');
        var isPubFlag = Boolean(body.isPublic);
        var qaSheet = ss.getSheetByName('Questions_QA');
        var qas = readSheetObjects(ss, 'Questions_QA');
        var qRow = -1;
        for (var qi = 0; qi < qas.length; qi++) {
          if (String(qas[qi].QuestionId) === qId) {
            qRow = qas[qi]._row;
            break;
          }
        }
        if (qRow < 0) {
          return jsonOut({ status: 'error', message: 'ไม่พบคำถามนี้ในระบบ' });
        }
        var repliedAt = nowIso();
        qaSheet.getRange(qRow, 8, 1, 3).setValues([[sanitizeCell(replyText), repliedAt, isPubFlag]]);
        return jsonOut({ status: 'ok', repliedAt: repliedAt, isPublic: isPubFlag });
      }

      if (type === 'change_pin') {
        var newPin = String(body.newPin || '').trim();
        if (newPin.length < 4 || newPin.length > 20) {
          return jsonOut({ status: 'error', message: 'รหัส PIN ใหม่ต้องมีความยาว 4–20 ตัวอักษร' });
        }
        PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', newPin);
        return jsonOut({ status: 'ok', message: 'เปลี่ยนรหัส PIN สำเร็จ' });
      }
    }

    // 3) Student Actions (Require Student Auth & Passcode when enabled)
    var stuAuth = verifyStudentAuth(ss, body.studentId, body.passcode);
    if (!stuAuth.ok) {
      return jsonOut({ status: 'error', code: stuAuth.code, message: stuAuth.message });
    }
    var stu = stuAuth.student;

    if (type === 'progress') {
      var lessonId = String(body.lessonId || '').trim();
      var lessonsList = readSheetObjects(ss, 'Lessons').map(hydrateLessonRow);
      var targetLesson = null;
      for (var jl = 0; jl < lessonsList.length; jl++) {
        if (lessonsList[jl].lessonId === lessonId) {
          targetLesson = lessonsList[jl];
          break;
        }
      }
      if (!targetLesson || targetLesson.status === 'Draft') {
        return jsonOut({ status: 'error', message: 'ไม่พบบทเรียนหรือบทเรียนยังไม่เผยแพร่' });
      }

      var progSheet = ss.getSheetByName('Student_Progress');
      var progRows = readSheetObjects(ss, 'Student_Progress');
      var existingP = null;
      for (var ip = 0; ip < progRows.length; ip++) {
        if (String(progRows[ip].StudentId) === String(stu.StudentId) && String(progRows[ip].LessonId) === lessonId) {
          existingP = progRows[ip];
          break;
        }
      }

      // ล็อกคะแนน Pre-test ครั้งแรกไว้ฝั่งเซิร์ฟเวอร์ และเก็บคะแนน Post-test สูงสุด
      var preScore = body.preTestScore !== undefined && body.preTestScore !== null && body.preTestScore !== '' ? Number(body.preTestScore) : '';
      if (existingP && existingP.PreTestScore !== '' && existingP.PreTestScore !== null && existingP.PreTestScore !== undefined) {
        preScore = Number(existingP.PreTestScore);
      }

      var incomingPost = body.postTestScore !== undefined && body.postTestScore !== null && body.postTestScore !== '' ? Number(body.postTestScore) : '';
      var postScore = incomingPost;
      if (existingP && existingP.PostTestScore !== '' && existingP.PostTestScore !== null && existingP.PostTestScore !== undefined) {
        var oldPost = Number(existingP.PostTestScore);
        postScore = incomingPost === '' ? oldPost : Math.max(oldPost, incomingPost);
      }

      var pct = Math.max(0, Math.min(100, Number(body.progressPct) || 0));
      var quizPassed = Boolean(body.quizPassed) || (existingP && (existingP.QuizPassed === true || String(existingP.QuizPassed).toLowerCase() === 'true'));
      var stateJson = JSON.stringify(body.state || {});
      var pTs = nowIso();

      var pRowVals = [
        sanitizeCell(stu.StudentId),
        sanitizeCell(lessonId),
        pTs,
        sanitizeCell(stu.StudentName),
        Number(stu.StudentNo) || 1,
        sanitizeCell(stu.ClassRoom),
        sanitizeCell(targetLesson.title || body.lessonTitle || ''),
        preScore,
        postScore,
        pct,
        quizPassed,
        stateJson
      ];

      if (existingP) {
        progSheet.getRange(existingP._row, 1, 1, 12).setValues([pRowVals]);
      } else {
        progSheet.appendRow(pRowVals);
      }
      return jsonOut({ status: 'ok', timestamp: pTs, preTestScore: preScore, postTestScore: postScore });
    }

    if (type === 'submission') {
      var sLessonId = String(body.lessonId || '').trim();
      var allL = readSheetObjects(ss, 'Lessons').map(hydrateLessonRow);
      var sLesson = null;
      for (var sl = 0; sl < allL.length; sl++) {
        if (allL[sl].lessonId === sLessonId) {
          sLesson = allL[sl];
          break;
        }
      }
      if (!sLesson || sLesson.status === 'Draft') {
        return jsonOut({ status: 'error', message: 'ไม่พบบทเรียนที่ต้องการส่งงาน' });
      }
      if (sLesson.status === 'Closed') {
        return jsonOut({ status: 'error', message: 'บทเรียนนี้ปิดรับส่งงานแล้ว' });
      }

      var subSheetS = ss.getSheetByName('Submissions');
      var subRowsS = readSheetObjects(ss, 'Submissions');
      var existingSub = null;
      for (var es = 0; es < subRowsS.length; es++) {
        if (String(subRowsS[es].StudentId) === String(stu.StudentId) && String(subRowsS[es].LessonId) === sLessonId) {
          existingSub = subRowsS[es];
          break;
        }
      }
      if (existingSub && Number(existingSub.TeacherStars) > 0) {
        return jsonOut({ status: 'error', message: 'ครูตรวจให้ดาวงานนี้แล้ว ไม่สามารถแก้ไขส่งทับได้' });
      }

      var answerText = String(body.answerText || '');
      var fileUrl = existingSub ? String(existingSub.FileUrl || '') : '';
      var driveFileId = existingSub ? String(existingSub.DriveFileId || '') : '';

      if (body.imageBase64) {
        var rawB64 = String(body.imageBase64);
        var mimeType = String(body.imageMime || 'image/jpeg').toLowerCase();
        var dataUrlMatch = rawB64.match(/^data:(image\/[a-zA-Z0-9+.-]+);base64,(.+)$/);
        if (dataUrlMatch) {
          mimeType = dataUrlMatch[1].toLowerCase();
          rawB64 = dataUrlMatch[2];
        }
        if (mimeType.indexOf('image/') !== 0) {
          return jsonOut({ status: 'error', message: 'อนุญาตให้อัปโหลดเฉพาะไฟล์รูปภาพเท่านั้น' });
        }

        var decoded = Utilities.base64Decode(rawB64);
        if (decoded.length > 2 * 1024 * 1024) {
          return jsonOut({ status: 'error', message: 'ขนาดไฟล์รูปภาพใหญ่เกินกำหนด (สูงสุด 2MB)' });
        }

        // ค้นหาหรือสร้างโฟลเดอร์ Google Drive
        var folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
        var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(DRIVE_FOLDER_NAME);

        // ย้ายไฟล์รูปเก่าของงานนี้ลงถังขยะเพื่อป้องกันไฟล์ขยะล้น Drive
        if (driveFileId) {
          try {
            var oldFile = DriveApp.getFileById(driveFileId);
            oldFile.setTrashed(true);
          } catch (_) {
            // ข้ามหากไฟล์เดิมถูกลบไปแล้วหรือไม่มีสิทธิ์
          }
        }

        var ext = mimeType === 'image/png' ? 'png' : (mimeType === 'image/webp' ? 'webp' : 'jpg');
        var rawFileName = stu.ClassRoom + '_' + stu.StudentNo + '_' + stu.StudentName + '_' + sLessonId + '.' + ext;
        var cleanFileName = rawFileName.replace(/[\\/:*?"<>|]/g, '-');
        var blob = Utilities.newBlob(decoded, mimeType, cleanFileName);
        var newFile = folder.createFile(blob);

        try {
          newFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        } catch (_) {
          // บัญชี Google Workspace ของโรงเรียนบางแห่งอาจจำกัดการแชร์ภายนอก
        }

        fileUrl = newFile.getUrl();
        driveFileId = newFile.getId();
      }

      var isLate = sLesson.dueDate ? isLateThailand(sLesson.dueDate) : false;
      var sTs = nowIso();
      var subVals = [
        sanitizeCell(stu.StudentId),
        sanitizeCell(sLessonId),
        sTs,
        sanitizeCell(stu.StudentName),
        Number(stu.StudentNo) || 1,
        sanitizeCell(stu.ClassRoom),
        sanitizeCell(answerText),
        sanitizeCell(fileUrl),
        sanitizeCell(driveFileId),
        isLate,
        existingSub ? (Number(existingSub.TeacherStars) || 0) : 0,
        existingSub ? sanitizeCell(existingSub.TeacherFeedback || '') : ''
      ];

      if (existingSub) {
        subSheetS.getRange(existingSub._row, 1, 1, 12).setValues([subVals]);
      } else {
        subSheetS.appendRow(subVals);
      }

      return jsonOut({
        status: 'ok',
        timestamp: sTs,
        fileUrl: fileUrl,
        driveFileId: driveFileId,
        isLate: isLate
      });
    }

    if (type === 'certificate') {
      var cLessonId = String(body.lessonId || '').trim();
      var certSheet = ss.getSheetByName('Certificates');
      var certRowsC = readSheetObjects(ss, 'Certificates');
      var existingCert = null;
      var existingCodes = {};
      for (var ec = 0; ec < certRowsC.length; ec++) {
        existingCodes[String(certRowsC[ec].CertId || '').toUpperCase()] = true;
        if (String(certRowsC[ec].StudentId) === String(stu.StudentId) && String(certRowsC[ec].LessonId) === cLessonId) {
          existingCert = certRowsC[ec];
        }
      }
      if (existingCert) {
        return jsonOut({
          status: 'ok',
          certId: String(existingCert.CertId),
          issuedAt: String(existingCert.IssuedAt),
          existing: true
        });
      }

      var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
      var certCode = String(body.certId || '').trim().toUpperCase();
      if (!/^CERT-[A-Z0-9]{6}$/.test(certCode) || existingCodes[certCode]) {
        do {
          var suffix = '';
          for (var ch = 0; ch < 6; ch++) {
            suffix += chars.charAt(Math.floor(Math.random() * chars.length));
          }
          certCode = 'CERT-' + suffix;
        } while (existingCodes[certCode]);
      }

      var issuedAt = nowIso();
      certSheet.appendRow([
        certCode,
        issuedAt,
        sanitizeCell(stu.StudentId),
        sanitizeCell(stu.StudentName),
        Number(stu.StudentNo) || 1,
        sanitizeCell(stu.ClassRoom),
        sanitizeCell(cLessonId),
        sanitizeCell(body.lessonTitle || '')
      ]);
      return jsonOut({
        status: 'ok',
        certId: certCode,
        issuedAt: issuedAt,
        existing: false
      });
    }

    if (type === 'ask_question') {
      var qLessonId = String(body.lessonId || '').trim();
      var qText = String(body.questionText || '').trim();
      if (!qText) {
        return jsonOut({ status: 'error', message: 'กรุณาพิมพ์คำถามก่อนส่ง' });
      }
      var qaSheetA = ss.getSheetByName('Questions_QA');
      var qIdNew = 'Q-' + Date.now() + '-' + Math.floor(100 + Math.random() * 900);
      var qTs = nowIso();
      var rowQ = [
        qIdNew,
        qTs,
        sanitizeCell(stu.StudentId),
        sanitizeCell(stu.StudentName),
        sanitizeCell(stu.ClassRoom),
        sanitizeCell(qLessonId),
        sanitizeCell(qText),
        '',
        '',
        false
      ];
      qaSheetA.appendRow(rowQ);
      return jsonOut({
        status: 'ok',
        question: {
          QuestionId: qIdNew,
          Timestamp: qTs,
          StudentId: String(stu.StudentId),
          StudentName: String(stu.StudentName),
          ClassRoom: String(stu.ClassRoom),
          LessonId: qLessonId,
          QuestionText: qText,
          TeacherReply: '',
          RepliedAt: '',
          IsPublic: false
        }
      });
    }

    return jsonOut({ status: 'error', message: 'ไม่รู้จักประเภทคำสั่ง: ' + type });
  } catch (err) {
    return jsonOut({
      status: 'error',
      message: err && err.message ? err.message : 'เกิดข้อผิดพลาดในการบันทึกข้อมูล'
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}
