// USM | File: Code.gs | Version: v1.3.0-beta | Updated: 2026-12-18
/**
 * UltraSuperMarkbook (USM) - Core Entry Points, Security, Release Notes & App Loader (Code.gs)
 */

const RELEASE_NOTES_DOC_ID = '1Z6vRG4S0fS2DldTGWtWQuPMM2FuEe8pCMIu9IAHtUWA';

const USM_RELEASE = {
  version: 'v1.1.0-beta',
  date: '2026-12-14',
  title: 'Course Spec Extractor & Calendar Clash Upgrades',
  notes: ['General stability and performance improvements.'],
  linkUrl: '',
  linkLabel: 'View Full Release Notes ↗'
};

function doGet(e) {
  const isDev = PropertiesService.getScriptProperties().getProperty('USM_ENV') === 'DEV';
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(isDev ? '[DEV] UltraSuperMarkbook (USM)' : 'UltraSuperMarkbook (USM)')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Central entry point when USM is called from a colleague's thin-wrapper Sheet.
 * Blocks internal helpers ending with '_' and restricts all write/AI endpoints to teachers.
 */
function dispatch(fnName, args) {
  if (!fnName || String(fnName).slice(-1) === '_' || typeof globalThis[fnName] !== 'function') {
    throw new Error('Blocked or unknown USM function: ' + fnName);
  }
  if (fnName !== 'getAppData') {
    assertTeacher_();
  }
  return globalThis[fnName].apply(null, args || []);
}

/* --- SECURITY & LOCK HELPERS --- */

function isCurrentUserTeacher_() {
  const userEmail = (Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  if (!userEmail) return false;
  const ownerEmail = (Session.getEffectiveUser().getEmail() || '').toLowerCase().trim();
  if (ownerEmail && userEmail === ownerEmail) return true;
  const cfgRow = getTabObjects_('Config').find(r => r.Setting_Key === 'Teacher_Email');
  const teacherEmail = String((cfgRow && cfgRow.Value) || '').toLowerCase().trim();
  return Boolean(teacherEmail) && userEmail === teacherEmail;
}

function assertTeacher_() {
  if (!isCurrentUserTeacher_()) {
    throw new Error('Unauthorized: Teacher access required.');
  }
}

function withScriptLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/* --- RELEASE NOTES --- */

function getReleaseInfo_() {
  const docId = extractDriveFileId_(RELEASE_NOTES_DOC_ID);
  if (!docId) return USM_RELEASE;

  const cache = CacheService.getScriptCache();
  const cached = cache.get('USM_RELEASE_CACHE_v2');
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  try {
    const doc = DocumentApp.openById(docId);
    const lines = doc.getBody().getText().split(/\r?\n/).map(l => l.trim()).filter(Boolean);
    const info = {
      version: '',
      date: '',
      title: "What's New in USM",
      notes: [],
      linkUrl: '',
      linkLabel: 'View Full Release Notes ↗'
    };

    let inNotes = false;
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];

      if (/^version\s*:/i.test(line)) {
        if (info.version) break; // Stop once the next (older) version block starts
        info.version = line.replace(/^version\s*:/i, '').trim();
        inNotes = false;
      } else if (!info.version) {
        continue; // Ignore any title or text above the newest Version: line
      } else if (/^[-–—_=]{3,}$/.test(line)) {
        continue; // Skip divider lines (e.g., ---)
      } else if (/^date\s*:/i.test(line)) {
        info.date = line.replace(/^date\s*:/i, '').trim();
        inNotes = false;
      } else if (/^title\s*:/i.test(line)) {
        info.title = line.replace(/^title\s*:/i, '').trim();
        inNotes = false;
      } else if (/^link\s*label\s*:/i.test(line)) {
        info.linkLabel = line.replace(/^link\s*label\s*:/i, '').trim();
        inNotes = false;
      } else if (/^link\s*:/i.test(line)) {
        info.linkUrl = line.replace(/^link\s*:/i, '').trim();
        inNotes = false;
      } else if (/^notes\s*:/i.test(line)) {
        inNotes = true;
      } else if (inNotes) {
        const cleaned = line.replace(/^(?:[•*]\s*|-\s+|-(?=[A-Za-z]))/, '').trim();
        if (cleaned) info.notes.push(cleaned);
      }
    }

    if (info.version) {
      cache.put('USM_RELEASE_CACHE_v2', JSON.stringify(info), 600);
      return info;
    }
  } catch (e) {
    // Falls back safely to USM_RELEASE if the Doc cannot be read
  }
  return USM_RELEASE;
}

function acknowledgeRelease(version) {
  assertTeacher_();
  if (version) {
    PropertiesService.getUserProperties().setProperty('USM_SEEN_VERSION', String(version));
  }
  return { success: true };
}

/* --- CORE DATABASE & SCHEMA HELPERS --- */

function getTabObjects_(tabName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(tabName);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = data.slice(1);

  return rows.map((row, idx) => {
    const obj = { _row: idx + 2 };
    headers.forEach((h, i) => {
      let val = row[i];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      obj[h] = val;
    });
    return obj;
  });
}

function ensureColumn_(sheet, colName, backfillVal) {
  if (!sheet || sheet.getLastRow() < 1) return;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  let colIdx = headers.indexOf(colName);
  if (colIdx === -1) {
    colIdx = headers.length;
    sheet.getRange(1, colIdx + 1)
      .setValue(colName)
      .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  }
  if (backfillVal !== undefined && sheet.getLastRow() > 1) {
    const range = sheet.getRange(2, colIdx + 1, sheet.getLastRow() - 1, 1);
    const vals = range.getValues();
    let changed = false;
    for (let i = 0; i < vals.length; i++) {
      if (vals[i][0] === '' || vals[i][0] === null) {
        vals[i][0] = backfillVal;
        changed = true;
      }
    }
    if (changed) range.setValues(vals);
  }
}

/**
 * Auto-migrates existing single-class spreadsheets into the Global -> Course -> Class schema.
 */
function ensureSchemaUpgrades_(config) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = ss.getSheetByName('Config');

  const ownerEmail = (Session.getEffectiveUser().getEmail() || '').toLowerCase().trim();
  if (ownerEmail && String(config.Teacher_Email || '').toLowerCase().trim() !== ownerEmail) {
    const cfgVals = cfgSheet.getDataRange().getValues();
    let updatedTeacher = false;
    for (let r = 1; r < cfgVals.length; r++) {
      if (cfgVals[r][0] === 'Teacher_Email') {
        cfgSheet.getRange(r + 1, 2).setValue(ownerEmail);
        updatedTeacher = true;
        break;
      }
    }
    if (!updatedTeacher) {
      cfgSheet.appendRow(['Teacher_Email', ownerEmail, 'Teacher Google email address']);
    }
    config.Teacher_Email = ownerEmail;
  }

  const defaults = [
    ['Default_L3_Boundaries', '{"3.0":80,"2.5":65,"2.0":50,"1.5":35,"1.0":20,"0.5":0}', 'Default Nido boundaries for L3 assessments (max 3.0)'],
    ['Default_L2_Boundaries', '{"2.0":75,"1.5":50,"1.0":25,"0.5":0}', 'Default Nido boundaries for L2 assessments (max 2.0)'],
    ['Demo_Mode', 'TRUE', 'Shows demo banner until teacher clears sample data'],
    ['Rotation_Calendar_ID', '', 'Google Calendar ID containing Day 1: ABCD / Day 2: EFGH events']
  ];

  defaults.forEach(([key, val, desc]) => {
    if (config[key] === undefined) {
      cfgSheet.appendRow([key, val, desc]);
      config[key] = val;
    }
  });

  // 1. Create Courses tab if missing
  let coursesSheet = ss.getSheetByName('Courses');
  if (!coursesSheet) {
    coursesSheet = ss.insertSheet('Courses');
    const cHeaders = ['Course_ID', 'Course_Name', 'Global_Alert_Threshold', 'Question_Alert_Percent', 'Spec_PDF_URL'];
    coursesSheet.getRange(1, 1, 1, cHeaders.length)
      .setValues([cHeaders]).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    coursesSheet.setFrozenRows(1);
    coursesSheet.appendRow([
      'CRS-01',
      config.Course_Name || 'IB Physics HL',
      Number(config.Global_Alert_Threshold || 4),
      Number(config.Question_Alert_Percent || 60),
      config.Spec_PDF_URL || ''
    ]);
  }

  // 2. Create Classes tab if missing
  let classesSheet = ss.getSheetByName('Classes');
  if (!classesSheet) {
    classesSheet = ss.insertSheet('Classes');
    const clHeaders = ['Class_ID', 'Course_ID', 'Class_Name', 'Block_Letter', 'Assessment_Calendar_ID'];
    classesSheet.getRange(1, 1, 1, clHeaders.length)
      .setValues([clHeaders]).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    classesSheet.setFrozenRows(1);
    const defaultBlock = config.Class_Block_Letter || 'C';
    classesSheet.appendRow([
      'CLS-01',
      'CRS-01',
      (config.Course_Name || 'IB Physics HL') + ' (Block ' + defaultBlock + ')',
      defaultBlock,
      config.Assessment_Calendar_ID || ''
    ]);
  }

  // 3. Ensure Agenda tab exists
  let agendaSheet = ss.getSheetByName('Agenda');
  if (!agendaSheet) {
    agendaSheet = ss.insertSheet('Agenda');
    const aHeaders = ['Agenda_ID', 'Date', 'Day_Label', 'Topic_Title', 'Resources_JSON', 'Homework', 'Published', 'Class_ID'];
    agendaSheet.getRange(1, 1, 1, aHeaders.length)
      .setValues([aHeaders]).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    agendaSheet.setFrozenRows(1);
  }

  // 4. Add relational IDs & Understandings column, backfilling existing rows safely
  const courses = getTabObjects_('Courses');
  const classes = getTabObjects_('Classes');
  const defaultCourseId = courses.length ? courses[0].Course_ID : 'CRS-01';
  const defaultClassId = classes.length ? classes[0].Class_ID : 'CLS-01';

  ensureColumn_(ss.getSheetByName('Questions'), 'Understandings');
  ensureColumn_(ss.getSheetByName('Taxonomy'), 'Course_ID', defaultCourseId);
  ensureColumn_(ss.getSheetByName('Students'), 'Class_ID', defaultClassId);
  ensureColumn_(ss.getSheetByName('Taxonomy'), 'Weight_HL');
  ensureColumn_(ss.getSheetByName('Taxonomy'), 'Weight_SL');
  ensureColumn_(ss.getSheetByName('Assessments'), 'Class_ID', defaultClassId);
  ensureColumn_(ss.getSheetByName('Assessments'), 'Weight', 1);
  ensureColumn_(ss.getSheetByName('Assessments'), 'Multi_Paper_Mode', 'Weighted');
  ensureColumn_(agendaSheet, 'Class_ID', defaultClassId);

  return config;
}

/**
 * Loads scoped app data for the requested Class_ID.
 * Enforces strict role-based isolation for student sessions.
 */
function getAppData(requestedClassId) {
  const userEmail = (Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  const isTeacher = isCurrentUserTeacher_();

  const configRows = getTabObjects_('Config');
  let config = {};
  configRows.forEach(r => { config[r.Setting_Key] = r.Value; });

  if (isTeacher) {
    const schemaCache = CacheService.getScriptCache();
    if (!schemaCache.get('USM_SCHEMA_OK_v2')) {
      config = ensureSchemaUpgrades_(config);
      schemaCache.put('USM_SCHEMA_OK_v2', '1', 21600);
    }
  }

  const allCourses = getTabObjects_('Courses');
  let classes = getTabObjects_('Classes');
  const allStudents = getTabObjects_('Students').filter(s => s.Active !== false && s.Active !== 'FALSE');

  // If student, restrict visible classes to only those they are enrolled in
  if (!isTeacher) {
    const myClassIds = new Set(
      allStudents
        .filter(s => String(s.Student_Email).toLowerCase().trim() === userEmail)
        .map(s => s.Class_ID)
    );
    classes = classes.filter(c => myClassIds.has(c.Class_ID));
  }

  const activeClass = classes.find(c => c.Class_ID === requestedClassId) || classes[0] || null;
  const activeClassId = activeClass ? activeClass.Class_ID : '';
  const activeCourse = activeClass
    ? (allCourses.find(cr => cr.Course_ID === activeClass.Course_ID) || allCourses[0] || {})
    : (allCourses[0] || {});

  // Filter records strictly to the active class (and self if student)
  let students = allStudents.filter(s => s.Class_ID === activeClassId);
  if (!isTeacher) {
    students = students
      .filter(s => String(s.Student_Email).toLowerCase().trim() === userEmail)
      .map(s => Object.assign({}, s, { Parent_Emails: '' }));
  }

  const myStuIds = new Set(students.map(s => s.Student_ID));
  const rawScores = getTabObjects_('Scores');

  // Filter out Hidden tests and mask unapproved PDF URLs for students
  let assessments = getTabObjects_('Assessments').filter(a => a.Class_ID === activeClassId);
  if (!isTeacher) {
    assessments = assessments
      .filter(a => a.Release_Status !== 'Hidden')
      .map(a => {
        const hasGradedScore = rawScores.some(
          sc => sc.Assessment_ID === a.Assessment_ID && myStuIds.has(sc.Student_ID) && sc.Marks_Awarded !== ''
        );
        const canDownload = a.Release_Status === 'All' || (a.Release_Status === 'Graded_Only' && hasGradedScore);
        return Object.assign({}, a, {
          Blank_Test_URL: canDownload ? a.Blank_Test_URL : '',
          Mark_Scheme_URL: canDownload ? a.Mark_Scheme_URL : ''
        });
      });
  }

  const asmIds = new Set(assessments.map(a => a.Assessment_ID));
  const questions = getTabObjects_('Questions').filter(q => asmIds.has(q.Assessment_ID));

  let scores = rawScores.filter(sc => asmIds.has(sc.Assessment_ID));
  if (!isTeacher) {
    scores = scores.filter(sc => myStuIds.has(sc.Student_ID));
  }

  let agenda = getTabObjects_('Agenda')
    .filter(a => a.Class_ID === activeClassId)
    .sort((a, b) => String(a.Date).localeCompare(String(b.Date)));
  if (!isTeacher) {
    agenda = agenda.filter(a => a.Published === true || String(a.Published).toUpperCase() === 'TRUE');
  }

  const taxonomy = getTabObjects_('Taxonomy').filter(t => !t.Course_ID || t.Course_ID === activeCourse.Course_ID);
  const linkedClasses = (isTeacher && activeClass)
    ? classes.filter(c => c.Course_ID === activeClass.Course_ID && c.Class_ID !== activeClassId)
    : [];

  const isDev = isTeacher && PropertiesService.getScriptProperties().getProperty('USM_ENV') === 'DEV';
  const rel = isTeacher ? getReleaseInfo_() : { version: '' };
  const userProps = PropertiesService.getUserProperties();
  const hasApiKey = isTeacher ? Boolean(userProps.getProperty('AI_API_KEY')) : false;
  const seenVersion = isTeacher ? (userProps.getProperty('USM_SEEN_VERSION') || '') : rel.version;
  const showReleasePopup = isTeacher && Boolean(rel.version) && seenVersion !== rel.version;

  const safeConfig = isTeacher ? config : {
    Primary_Scale_Name: config.Primary_Scale_Name || 'IB',
    Secondary_Scale_Name: config.Secondary_Scale_Name || 'Nido',
    Default_L3_Boundaries: config.Default_L3_Boundaries || '',
    Default_L2_Boundaries: config.Default_L2_Boundaries || ''
  };

  const safeCourses = isTeacher ? allCourses : [Object.assign({}, activeCourse, { Spec_PDF_URL: '' })];

  return {
    userEmail,
    isTeacher,
    isDev,
    hasApiKey,
    aiModel: isTeacher ? getAiModel_() : '',
    config: safeConfig,
    releaseInfo: isTeacher ? rel : null,
    showReleasePopup: showReleasePopup,
    courses: safeCourses,
    classes,
    activeClass,
    activeCourse: safeCourses[0] || {},
    linkedClasses,
    gradeScales: getTabObjects_('Grade_Scales'),
    taxonomy,
    students,
    assessments,
    questions,
    scores,
    emailTemplates: isTeacher ? getTabObjects_('Email_Templates') : [],
    agenda
  };
}