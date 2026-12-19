// USM | File: C03_student settings | Version: v1.2.0-beta | Updated: 2026-12-18
/**
 * UltraSuperMarkbook (USM) - Students, Global Settings, Boundaries & Gmail Drafts (03_Students_Settings.gs)
 */

function saveStudentNidoOverride(activeClassId, studentId, nidoGrade) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Students');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('Student_ID');
  const ovCol = headers.indexOf('Manual_Secondary_Override');

  for (let r = 1; r < data.length; r++) {
    if (data[r][idCol] === studentId) {
      sheet.getRange(r + 1, ovCol + 1).setValue(nidoGrade === '' ? '' : Number(nidoGrade));
      break;
    }
  }
  return getAppData(activeClassId);
}

function saveGlobalSettings(activeClassId, updates, apiKey, aiModel) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Config');
  const data = sheet.getDataRange().getValues();

  Object.keys(updates || {}).forEach(key => {
    let found = false;
    for (let r = 1; r < data.length; r++) {
      if (data[r][0] === key) {
        sheet.getRange(r + 1, 2).setValue(updates[key]);
        found = true;
        break;
      }
    }
    if (!found) sheet.appendRow([key, updates[key], '']);
  });

  if (apiKey && apiKey.trim() !== '') {
    PropertiesService.getUserProperties().setProperty('AI_API_KEY', apiKey.trim());
  }
  if (aiModel && aiModel.trim() !== '') {
    PropertiesService.getUserProperties().setProperty('AI_MODEL', aiModel.trim());
  }
  return getAppData(activeClassId);
}

function saveDefaultBoundaries(activeClassId, l4Bounds, l3Bounds, l2Bounds) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const scaleSheet = ss.getSheetByName('Grade_Scales');
  if (scaleSheet && l4Bounds) {
    const vals = scaleSheet.getDataRange().getValues();
    const headers = vals[0];
    const gradeIdx = headers.indexOf('Primary_Grade');
    const pctIdx = headers.indexOf('Default_Min_Percent');
    if (gradeIdx > -1 && pctIdx > -1) {
      for (let r = 1; r < vals.length; r++) {
        const gKey = String(vals[r][gradeIdx]);
        if (l4Bounds[gKey] !== undefined) {
          scaleSheet.getRange(r + 1, pctIdx + 1).setValue(Number(l4Bounds[gKey]));
        }
      }
    }
  }

  const cfgSheet = ss.getSheetByName('Config');
  if (cfgSheet) {
    const updates = {
      Default_L3_Boundaries: JSON.stringify(l3Bounds || {}),
      Default_L2_Boundaries: JSON.stringify(l2Bounds || {})
    };
    const data = cfgSheet.getDataRange().getValues();
    Object.keys(updates).forEach(function(key) {
      let found = false;
      for (let r = 1; r < data.length; r++) {
        if (data[r][0] === key) {
          cfgSheet.getRange(r + 1, 2).setValue(updates[key]);
          found = true;
          break;
        }
      }
      if (!found) cfgSheet.appendRow([key, updates[key], '']);
    });
  }

  return getAppData(activeClassId);
}

function importStudentsBatch(activeClassId, studentsList) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Students');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  const rows = studentsList.map(s => {
    const row = new Array(headers.length).fill('');
    row[headers.indexOf('Student_ID')] = 'STU-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    row[headers.indexOf('Full_Name')] = s.name;
    row[headers.indexOf('Student_Email')] = s.email;
    row[headers.indexOf('Parent_Emails')] = s.parentEmails || '';
    row[headers.indexOf('Section')] = s.section || '';
    row[headers.indexOf('Course_Level')] = s.level || 'HL';
    row[headers.indexOf('Target_Grade')] = s.target ? Number(s.target) : '';
    row[headers.indexOf('Active')] = true;
    row[headers.indexOf('Class_ID')] = activeClassId;
    return row;
  });

  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
  }
  return getAppData(activeClassId);
}

function updateStudent(activeClassId, stu) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Students');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('Student_ID');

  for (let r = 1; r < data.length; r++) {
    if (data[r][idCol] === stu.Student_ID) {
      sheet.getRange(r + 1, headers.indexOf('Full_Name') + 1).setValue(stu.Full_Name);
      sheet.getRange(r + 1, headers.indexOf('Student_Email') + 1).setValue(stu.Student_Email);
      sheet.getRange(r + 1, headers.indexOf('Parent_Emails') + 1).setValue(stu.Parent_Emails);
      sheet.getRange(r + 1, headers.indexOf('Course_Level') + 1).setValue(stu.Course_Level);
      sheet.getRange(r + 1, headers.indexOf('Target_Grade') + 1).setValue(stu.Target_Grade === '' ? '' : Number(stu.Target_Grade));
      break;
    }
  }
  return getAppData(activeClassId);
}

function deactivateStudent(activeClassId, studentId) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Students');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('Student_ID');
  const actCol = headers.indexOf('Active');

  for (let r = 1; r < data.length; r++) {
    if (data[r][idCol] === studentId) {
      sheet.getRange(r + 1, actCol + 1).setValue(false);
      break;
    }
  }
  return getAppData(activeClassId);
}

function saveEmailTemplate(activeClassId, tpl) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Email_Templates');
  const data = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (data[r][0] === tpl.Template_ID) {
      sheet.getRange(r + 1, 3, 1, 3).setValues([[tpl.Tone_Label, tpl.Subject_Template, tpl.Body_Template]]);
      return getAppData(activeClassId);
    }
  }
  sheet.appendRow(['TPL-' + Utilities.getUuid().slice(0, 6).toUpperCase(), 'Single_Test', tpl.Tone_Label, tpl.Subject_Template, tpl.Body_Template]);
  return getAppData(activeClassId);
}

function clearDemoData(activeClassId) {
  assertTeacher_();
  return withScriptLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ['Students', 'Assessments', 'Questions', 'Scores', 'Agenda'].forEach(tab => {
      const sheet = ss.getSheetByName(tab);
      if (sheet && sheet.getLastRow() > 1) {
        sheet.deleteRows(2, sheet.getLastRow() - 1);
      }
    });
    return saveGlobalSettings(activeClassId, { Demo_Mode: 'FALSE' }, '');
  });
}

function createGmailDraft(toEmails, ccEmail, subject, body) {
  assertTeacher_();
  const options = {};
  if (ccEmail && ccEmail.trim() !== '') options.cc = ccEmail.trim();
  GmailApp.createDraft(toEmails.trim(), subject, body, options);
  return { success: true };
}