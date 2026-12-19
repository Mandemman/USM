// USM | File: 02 Markbook | Version: v1.3.0-beta | Updated: 2026-12-18
/**
 * UltraSuperMarkbook (USM) - Courses, Classes, Markbook, Assessments & Taxonomy (02_Markbook.gs)
 */

/* --- COURSES & CLASSES MANAGEMENT --- */

function saveCourse(activeClassId, courseObj) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Courses');
  const data = sheet.getDataRange().getValues();

  if (courseObj.Course_ID) {
    for (let r = 1; r < data.length; r++) {
      if (data[r][0] === courseObj.Course_ID) {
        sheet.getRange(r + 1, 2, 1, 4).setValues([[
          courseObj.Course_Name,
          Number(courseObj.Global_Alert_Threshold || 4),
          Number(courseObj.Question_Alert_Percent || 60),
          courseObj.Spec_PDF_URL || ''
        ]]);
        return getAppData(activeClassId);
      }
    }
  }

  const newId = 'CRS-' + Utilities.getUuid().slice(0, 6).toUpperCase();
  sheet.appendRow([
    newId,
    courseObj.Course_Name,
    Number(courseObj.Global_Alert_Threshold || 4),
    Number(courseObj.Question_Alert_Percent || 60),
    courseObj.Spec_PDF_URL || ''
  ]);

  // Seed default Paper & AO taxonomy only if the modal isn't immediately saving custom/AI rows
  if (!courseObj.skipDefaultTaxonomy) {
    const taxSheet = ss.getSheetByName('Taxonomy');
    const taxHeaders = taxSheet.getRange(1, 1, 1, taxSheet.getLastColumn()).getValues()[0];
    const typeCol = taxHeaders.indexOf('Type');
    const codeCol = taxHeaders.indexOf('Code');
    const labelCol = taxHeaders.indexOf('Label');
    const wHlCol = taxHeaders.indexOf('Weight_HL');
    const wSlCol = taxHeaders.indexOf('Weight_SL');
    const cidCol = taxHeaders.indexOf('Course_ID');
    const seedRows = [
      ['Paper', '1A', 'Paper 1A', 20, 20],
      ['Paper', '1B', 'Paper 1B', 20, 20],
      ['Paper', '2', 'Paper 2', 40, 40],
      ['Paper', 'IA', 'Internal Assessment', 20, 20],
      ['AO', 'AO1', 'Knowledge & understanding', '', ''],
      ['AO', 'AO2', 'Application', '', ''],
      ['AO', 'AO3', 'Analysis & evaluation', '', ''],
      ['Topic', 'Unit 1', 'General Topic 1', '', '']
    ].map(r => {
      const row = new Array(taxHeaders.length).fill('');
      if (typeCol !== -1) row[typeCol] = r[0];
      if (codeCol !== -1) row[codeCol] = r[1];
      if (labelCol !== -1) row[labelCol] = r[2];
      if (wHlCol !== -1) row[wHlCol] = r[3];
      if (wSlCol !== -1) row[wSlCol] = r[4];
      if (cidCol !== -1) row[cidCol] = newId;
      return row;
    });
    taxSheet.getRange(taxSheet.getLastRow() + 1, 1, seedRows.length, taxHeaders.length).setValues(seedRows);
  }

  const appData = getAppData(activeClassId);
  appData.newCourseId = newId;
  return appData;
}

function saveClass(activeClassId, classObj) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Classes');
  const data = sheet.getDataRange().getValues();

  if (classObj.Class_ID) {
    for (let r = 1; r < data.length; r++) {
      if (data[r][0] === classObj.Class_ID) {
        sheet.getRange(r + 1, 2, 1, 4).setValues([[
          classObj.Course_ID,
          classObj.Class_Name,
          String(classObj.Block_Letter || '').toUpperCase().trim(),
          classObj.Assessment_Calendar_ID || ''
        ]]);
        return getAppData(classObj.Class_ID);
      }
    }
  }

  const newId = 'CLS-' + Utilities.getUuid().slice(0, 6).toUpperCase();
  sheet.appendRow([
    newId,
    classObj.Course_ID,
    classObj.Class_Name,
    String(classObj.Block_Letter || '').toUpperCase().trim(),
    classObj.Assessment_Calendar_ID || ''
  ]);
  return getAppData(newId);
}

/* --- MARKBOOK & SCORES --- */

function saveStudentScores(activeClassId, assessmentId, studentId, scoreUpdates) {
  assertTeacher_();
  return withScriptLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Scores');
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const colIdx = {
      id: headers.indexOf('Score_ID'), asm: headers.indexOf('Assessment_ID'),
      q: headers.indexOf('Question_ID'), stu: headers.indexOf('Student_ID'),
      marks: headers.indexOf('Marks_Awarded'), status: headers.indexOf('Status'),
      comment: headers.indexOf('Comment')
    };

    const existingMap = {};
    for (let r = 1; r < data.length; r++) {
      if (data[r][colIdx.asm] === assessmentId && data[r][colIdx.stu] === studentId) {
        existingMap[data[r][colIdx.q]] = r + 1;
      }
    }

    const maxMarksMap = {};
    getTabObjects_('Questions')
      .filter(q => String(q.Assessment_ID) === String(assessmentId))
      .forEach(q => { maxMarksMap[String(q.Question_ID)] = Number(q.Max_Marks); });

    const rowsToAppend = [];
    scoreUpdates.forEach(item => {
      const marksVal = item.marks === '' || item.marks === null ? '' : Number(item.marks);
      if (marksVal !== '') {
        const maxAllowed = maxMarksMap[String(item.questionId)];
        if (isNaN(marksVal) || marksVal < 0 || (maxAllowed !== undefined && marksVal > maxAllowed)) {
          throw new Error('Invalid mark (' + marksVal + ') for question ' + item.questionId + '.');
        }
      }
      if (existingMap[item.questionId]) {
        const rowNum = existingMap[item.questionId];
        sheet.getRange(rowNum, colIdx.marks + 1).setValue(marksVal);
        sheet.getRange(rowNum, colIdx.status + 1).setValue(item.status || 'Graded');
        sheet.getRange(rowNum, colIdx.comment + 1).setValue(item.comment || '');
      } else {
        const newRow = new Array(headers.length).fill('');
        newRow[colIdx.id] = 'SCR-' + Utilities.getUuid().slice(0, 8);
        newRow[colIdx.asm] = assessmentId;
        newRow[colIdx.q] = item.questionId;
        newRow[colIdx.stu] = studentId;
        newRow[colIdx.marks] = marksVal;
        newRow[colIdx.status] = item.status || 'Graded';
        newRow[colIdx.comment] = item.comment || '';
        rowsToAppend.push(newRow);
      }
    });

    if (rowsToAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
    }
    return getAppData(activeClassId);
  });
}

function updateAssessmentBoundaries(activeClassId, assessmentId, boundariesObj) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Assessments');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('Assessment_ID');
  const bCol = headers.indexOf('Boundaries_JSON');

  for (let r = 1; r < data.length; r++) {
    if (data[r][idCol] === assessmentId) {
      sheet.getRange(r + 1, bCol + 1).setValue(JSON.stringify(boundariesObj));
      break;
    }
  }
  return getAppData(activeClassId);
}

function createAssessment(activeClassId, payload) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const asmSheet = ss.getSheetByName('Assessments');
  const qSheet = ss.getSheetByName('Questions');
  const asmId = 'ASM-' + Utilities.getUuid().slice(0, 6).toUpperCase();

  const configRows = getTabObjects_('Config');
  let config = {};
  configRows.forEach(r => { config[r.Setting_Key] = r.Value; });

  let boundariesJson = '';
  if (payload.level === 'L3') boundariesJson = config.Default_L3_Boundaries;
  else if (payload.level === 'L2') boundariesJson = config.Default_L2_Boundaries;
  else {
    const scales = getTabObjects_('Grade_Scales');
    const defaultBoundaries = {};
    scales.forEach(g => { defaultBoundaries[g.Primary_Grade] = Number(g.Default_Min_Percent); });
    boundariesJson = JSON.stringify(defaultBoundaries);
  }

  const asmHeaders = asmSheet.getRange(1, 1, 1, asmSheet.getLastColumn()).getValues()[0];
  const asmRow = new Array(asmHeaders.length).fill('');
  asmRow[asmHeaders.indexOf('Assessment_ID')] = asmId;
  asmRow[asmHeaders.indexOf('Title')] = payload.title;
  asmRow[asmHeaders.indexOf('Date')] = payload.date;
  asmRow[asmHeaders.indexOf('Level')] = payload.level;
  asmRow[asmHeaders.indexOf('Entry_Mode')] = payload.entryMode;
  asmRow[asmHeaders.indexOf('Boundaries_JSON')] = boundariesJson;
  asmRow[asmHeaders.indexOf('Blank_Test_URL')] = payload.blankUrl || '';
  asmRow[asmHeaders.indexOf('Mark_Scheme_URL')] = payload.markSchemeUrl || '';
  asmRow[asmHeaders.indexOf('Release_Status')] = payload.releaseStatus || 'Graded_Only';
  asmRow[asmHeaders.indexOf('Class_ID')] = activeClassId;
  if (asmHeaders.indexOf('Weight') !== -1) asmRow[asmHeaders.indexOf('Weight')] = Number(payload.weight) > 0 ? Number(payload.weight) : 1;
  if (asmHeaders.indexOf('Multi_Paper_Mode') !== -1) asmRow[asmHeaders.indexOf('Multi_Paper_Mode')] = payload.multiPaperMode || 'Weighted';
  asmSheet.appendRow(asmRow);

  const qHeaders = qSheet.getRange(1, 1, 1, qSheet.getLastColumn()).getValues()[0];
  const qRows = payload.questions.map(q => {
    const row = new Array(qHeaders.length).fill('');
    row[qHeaders.indexOf('Question_ID')] = 'Q-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    row[qHeaders.indexOf('Assessment_ID')] = asmId;
    row[qHeaders.indexOf('Q_Label')] = q.label;
    row[qHeaders.indexOf('Max_Marks')] = Number(q.maxMarks);
    row[qHeaders.indexOf('Topic_Code')] = q.topic || '';
    row[qHeaders.indexOf('AO_Code')] = q.ao || '';
    row[qHeaders.indexOf('Paper_Code')] = q.paper || '';
    if (qHeaders.indexOf('Understandings') !== -1) row[qHeaders.indexOf('Understandings')] = q.understandings || '';
    return row;
  });

  if (qRows.length > 0) {
    qSheet.getRange(qSheet.getLastRow() + 1, 1, qRows.length, qHeaders.length).setValues(qRows);
  }

  const data = getAppData(activeClassId);
  data.newAssessmentId = asmId;
  return data;
}

/**
 * Clones an assessment's structure & questions to a linked block (so teachers can create Version B easily).
 */
function cloneAssessmentToClass(sourceAsmId, targetClassId) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const asmSheet = ss.getSheetByName('Assessments');
  const qSheet = ss.getSheetByName('Questions');

  const sourceAsm = getTabObjects_('Assessments').find(a => a.Assessment_ID === sourceAsmId);
  if (!sourceAsm) throw new Error('Source assessment not found.');
  const sourceQs = getTabObjects_('Questions').filter(q => q.Assessment_ID === sourceAsmId);

  const newAsmId = 'ASM-' + Utilities.getUuid().slice(0, 6).toUpperCase();
  const asmHeaders = asmSheet.getRange(1, 1, 1, asmSheet.getLastColumn()).getValues()[0];
  const asmRow = new Array(asmHeaders.length).fill('');
  asmRow[asmHeaders.indexOf('Assessment_ID')] = newAsmId;
  asmRow[asmHeaders.indexOf('Title')] = sourceAsm.Title + ' (Copy)';
  asmRow[asmHeaders.indexOf('Date')] = sourceAsm.Date;
  asmRow[asmHeaders.indexOf('Level')] = sourceAsm.Level;
  asmRow[asmHeaders.indexOf('Entry_Mode')] = sourceAsm.Entry_Mode;
  asmRow[asmHeaders.indexOf('Boundaries_JSON')] = sourceAsm.Boundaries_JSON;
  asmRow[asmHeaders.indexOf('Blank_Test_URL')] = '';
  asmRow[asmHeaders.indexOf('Mark_Scheme_URL')] = '';
  asmRow[asmHeaders.indexOf('Release_Status')] = 'Graded_Only';
  asmRow[asmHeaders.indexOf('Class_ID')] = targetClassId;
  if (asmHeaders.indexOf('Weight') !== -1) asmRow[asmHeaders.indexOf('Weight')] = Number(sourceAsm.Weight) > 0 ? Number(sourceAsm.Weight) : 1;
  if (asmHeaders.indexOf('Multi_Paper_Mode') !== -1) asmRow[asmHeaders.indexOf('Multi_Paper_Mode')] = sourceAsm.Multi_Paper_Mode || 'Weighted';
  asmSheet.appendRow(asmRow);

  const qHeaders = qSheet.getRange(1, 1, 1, qSheet.getLastColumn()).getValues()[0];
  const qRows = sourceQs.map(q => {
    const row = new Array(qHeaders.length).fill('');
    row[qHeaders.indexOf('Question_ID')] = 'Q-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    row[qHeaders.indexOf('Assessment_ID')] = newAsmId;
    row[qHeaders.indexOf('Q_Label')] = q.Q_Label;
    row[qHeaders.indexOf('Max_Marks')] = q.Max_Marks;
    row[qHeaders.indexOf('Topic_Code')] = q.Topic_Code;
    row[qHeaders.indexOf('AO_Code')] = q.AO_Code;
    row[qHeaders.indexOf('Paper_Code')] = q.Paper_Code;
    if (qHeaders.indexOf('Understandings') !== -1) row[qHeaders.indexOf('Understandings')] = q.Understandings || '';
    return row;
  });

  if (qRows.length > 0) {
    qSheet.getRange(qSheet.getLastRow() + 1, 1, qRows.length, qHeaders.length).setValues(qRows);
  }
  return { success: true, newAsmId };
}

function updateAssessment(activeClassId, assessmentId, payload) {
  assertTeacher_();
  return withScriptLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const asmSheet = ss.getSheetByName('Assessments');
    const qSheet = ss.getSheetByName('Questions');
    const scSheet = ss.getSheetByName('Scores');
    if (!asmSheet || !qSheet) throw new Error('Assessments or Questions tab not found.');

    // 1. Update Assessments row
    const asmVals = asmSheet.getDataRange().getValues();
    const aHead = asmVals[0];
    const aIdIdx = aHead.indexOf('Assessment_ID');
    const aTitleIdx = aHead.indexOf('Title');
    const aDateIdx = aHead.indexOf('Date');
    const aLevelIdx = aHead.indexOf('Level');
    const aModeIdx = aHead.indexOf('Entry_Mode');
    const aBlankIdx = aHead.indexOf('Blank_Test_URL');
    const aMsIdx = aHead.indexOf('Mark_Scheme_URL');
    const aRelIdx = aHead.indexOf('Release_Status');
    const aBoundIdx = aHead.indexOf('Boundaries_JSON');
    const aWeightIdx = aHead.indexOf('Weight');
    const aMultiIdx = aHead.indexOf('Multi_Paper_Mode');

    let foundAsm = false;
    for (let r = 1; r < asmVals.length; r++) {
      if (String(asmVals[r][aIdIdx]) === String(assessmentId)) {
        foundAsm = true;
        const oldLevel = aLevelIdx > -1 ? String(asmVals[r][aLevelIdx]) : '';
        if (aTitleIdx > -1) asmSheet.getRange(r + 1, aTitleIdx + 1).setValue(payload.title);
        if (aDateIdx > -1) asmSheet.getRange(r + 1, aDateIdx + 1).setValue(payload.date);
        if (aLevelIdx > -1) asmSheet.getRange(r + 1, aLevelIdx + 1).setValue(payload.level);
        if (aModeIdx > -1) asmSheet.getRange(r + 1, aModeIdx + 1).setValue(payload.entryMode);
        if (aBlankIdx > -1) asmSheet.getRange(r + 1, aBlankIdx + 1).setValue(payload.blankUrl || '');
        if (aMsIdx > -1) asmSheet.getRange(r + 1, aMsIdx + 1).setValue(payload.markSchemeUrl || '');
        if (aRelIdx > -1 && payload.releaseStatus) asmSheet.getRange(r + 1, aRelIdx + 1).setValue(payload.releaseStatus);
        if (aWeightIdx > -1) asmSheet.getRange(r + 1, aWeightIdx + 1).setValue(Number(payload.weight) > 0 ? Number(payload.weight) : 1);
        if (aMultiIdx > -1 && payload.multiPaperMode) asmSheet.getRange(r + 1, aMultiIdx + 1).setValue(payload.multiPaperMode);

        // Reset boundaries only if the assessment level changed (e.g., L3 -> L4)
        if (aBoundIdx > -1 && oldLevel !== String(payload.level)) {
          asmSheet.getRange(r + 1, aBoundIdx + 1).setValue('');
        }
        break;
      }
    }
    if (!foundAsm) throw new Error('Assessment not found.');

    // 2. Sync Questions (preserve existing Question_IDs so student scores stay intact)
    const qVals = qSheet.getDataRange().getValues();
    const qHead = qVals[0];
    const qIdIdx = qHead.indexOf('Question_ID');
    const qAsmIdx = qHead.indexOf('Assessment_ID');
    const qLblIdx = qHead.indexOf('Q_Label');
    const qMaxIdx = qHead.indexOf('Max_Marks');
    const qTopIdx = qHead.indexOf('Topic_Code');
    const qAoIdx = qHead.indexOf('AO_Code');
    const qPapIdx = qHead.indexOf('Paper_Code');
    const qUndIdx = qHead.indexOf('Understandings');
    const qOrdIdx = qHead.indexOf('Order_Index') > -1 ? qHead.indexOf('Order_Index') : qHead.indexOf('Q_Order');

    const incoming = payload.questions || [];
    const keepIds = incoming.map(function(q) { return String(q.questionId || ''); }).filter(Boolean);
    const removedIds = [];

    for (let r = qVals.length - 1; r >= 1; r--) {
      if (String(qVals[r][qAsmIdx]) === String(assessmentId)) {
        const existingQid = String(qVals[r][qIdIdx]);
        if (keepIds.indexOf(existingQid) === -1) {
          removedIds.push(existingQid);
          qSheet.deleteRow(r + 1);
        }
      }
    }

    // Clean up scores for deleted questions
    if (scSheet && removedIds.length > 0) {
      const scVals = scSheet.getDataRange().getValues();
      const scHead = scVals[0];
      const scQidIdx = scHead.indexOf('Question_ID');
      if (scQidIdx > -1) {
        for (let r = scVals.length - 1; r >= 1; r--) {
          if (removedIds.indexOf(String(scVals[r][scQidIdx])) > -1) {
            scSheet.deleteRow(r + 1);
          }
        }
      }
    }

    // Update existing questions or append new ones
    const freshQVals = qSheet.getDataRange().getValues();
    incoming.forEach(function(q, idx) {
      const qid = String(q.questionId || '').trim();
      let updated = false;
      if (qid) {
        for (let r = 1; r < freshQVals.length; r++) {
          if (String(freshQVals[r][qIdIdx]) === qid) {
            if (qLblIdx > -1) qSheet.getRange(r + 1, qLblIdx + 1).setValue(q.label);
            if (qMaxIdx > -1) qSheet.getRange(r + 1, qMaxIdx + 1).setValue(Number(q.maxMarks) || 1);
            if (qTopIdx > -1) qSheet.getRange(r + 1, qTopIdx + 1).setValue(q.topic || '');
            if (qAoIdx > -1) qSheet.getRange(r + 1, qAoIdx + 1).setValue(q.ao || '');
            if (qPapIdx > -1) qSheet.getRange(r + 1, qPapIdx + 1).setValue(q.paper || '');
            if (qUndIdx > -1) qSheet.getRange(r + 1, qUndIdx + 1).setValue(q.understandings || '');
            if (qOrdIdx > -1) qSheet.getRange(r + 1, qOrdIdx + 1).setValue(idx + 1);
            updated = true;
            break;
          }
        }
      }
      if (!updated) {
        const row = new Array(qHead.length).fill('');
        if (qIdIdx > -1) row[qIdIdx] = 'Q-' + Utilities.getUuid().slice(0, 6).toUpperCase();
        if (qAsmIdx > -1) row[qAsmIdx] = assessmentId;
        if (qLblIdx > -1) row[qLblIdx] = q.label;
        if (qMaxIdx > -1) row[qMaxIdx] = Number(q.maxMarks) || 1;
        if (qTopIdx > -1) row[qTopIdx] = q.topic || '';
        if (qAoIdx > -1) row[qAoIdx] = q.ao || '';
        if (qPapIdx > -1) row[qPapIdx] = q.paper || '';
        if (qUndIdx > -1) row[qUndIdx] = q.understandings || '';
        if (qOrdIdx > -1) row[qOrdIdx] = idx + 1;
        qSheet.appendRow(row);
      }
    });

    return getAppData(activeClassId);
  });
}

function deleteAssessment(activeClassId, assessmentId) {
  assertTeacher_();
  return withScriptLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ['Scores', 'Questions', 'Assessments'].forEach(function(tabName) {
      const sheet = ss.getSheetByName(tabName);
      if (!sheet) return;
      const vals = sheet.getDataRange().getValues();
      const asmIdx = vals[0].indexOf('Assessment_ID');
      if (asmIdx === -1) return;
      for (let r = vals.length - 1; r >= 1; r--) {
        if (String(vals[r][asmIdx]) === String(assessmentId)) {
          sheet.deleteRow(r + 1);
        }
      }
    });
    return getAppData(activeClassId);
  });
}

/* --- COURSE TOPICS & TAXONOMY --- */

function getCourseTopics(courseId) {
  assertTeacher_();
  const allTopics = getTabObjects_('Taxonomy').filter(function(t) { return t.Type === 'Topic'; });
  const assigned = allTopics.filter(function(t) { return String(t.Course_ID || '') === String(courseId || ''); });
  const list = assigned.length > 0 ? assigned : allTopics.filter(function(t) { return !t.Course_ID; });
  return list.map(function(t) {
    return { code: String(t.Code || ''), label: String(t.Label || '') };
  });
}

function saveCourseTopics(activeClassId, courseId, topics) {
  assertTeacher_();
  return withScriptLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Taxonomy');
    if (!sheet) throw new Error('Taxonomy tab not found in spreadsheet.');

    const values = sheet.getDataRange().getValues();
    const headers = values[0];
    const idIdx = headers.indexOf('Taxonomy_ID');
    const courseIdx = headers.indexOf('Course_ID');
    const typeIdx = headers.indexOf('Type');
    const codeIdx = headers.indexOf('Code');
    const labelIdx = headers.indexOf('Label');

    if (typeIdx === -1 || codeIdx === -1 || labelIdx === -1) {
      throw new Error('Taxonomy sheet is missing required columns (Type, Code, Label).');
    }

    const courses = getTabObjects_('Courses');
    const isFirstCourse = courses.length > 0 && String(courses[0].Course_ID) === String(courseId);

    for (let r = values.length - 1; r >= 1; r--) {
      if (String(values[r][typeIdx]) === 'Topic') {
        const rowCid = courseIdx > -1 ? String(values[r][courseIdx] || '') : '';
        if (rowCid === String(courseId) || (isFirstCourse && rowCid === '') || courseIdx === -1) {
          sheet.deleteRow(r + 1);
        }
      }
    }

    (topics || []).forEach(function(t) {
      const code = String(t.code || '').trim();
      const label = String(t.label || '').trim();
      if (!code) return;
      const newRow = new Array(headers.length).fill('');
      if (idIdx > -1) newRow[idIdx] = 'TAX_' + Utilities.getUuid().slice(0, 6);
      if (courseIdx > -1) newRow[courseIdx] = courseId;
      newRow[typeIdx] = 'Topic';
      newRow[codeIdx] = code;
      newRow[labelIdx] = label || code;
      sheet.appendRow(newRow);
    });

    return getAppData(activeClassId);
  });
}

function getCourseTaxonomy(courseId) {
  assertTeacher_();
  const all = getTabObjects_('Taxonomy');
  const pickType = function(typeName) {
    const byType = all.filter(function(t) { return t.Type === typeName; });
    const assigned = byType.filter(function(t) { return String(t.Course_ID || '') === String(courseId || ''); });
    const list = assigned.length > 0 ? assigned : byType.filter(function(t) { return !t.Course_ID; });
    return list.map(function(t) {
      return {
        code: String(t.Code || ''),
        label: String(t.Label || ''),
        weightHL: t.Weight_HL !== '' && t.Weight_HL !== undefined ? Number(t.Weight_HL) : '',
        weightSL: t.Weight_SL !== '' && t.Weight_SL !== undefined ? Number(t.Weight_SL) : ''
      };
    });
  };
  return {
    topics: pickType('Topic'),
    aos: pickType('AO'),
    papers: pickType('Paper')
  };
}

function saveCourseTaxonomy(activeClassId, courseId, taxPayload) {
  assertTeacher_();
  return withScriptLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Taxonomy');
    if (!sheet) throw new Error('Taxonomy tab not found in spreadsheet.');

    const values = sheet.getDataRange().getValues();
    const headers = values[0];
    const idIdx = headers.indexOf('Taxonomy_ID');
    const courseIdx = headers.indexOf('Course_ID');
    const typeIdx = headers.indexOf('Type');
    const codeIdx = headers.indexOf('Code');
    const labelIdx = headers.indexOf('Label');
    const wHlIdx = headers.indexOf('Weight_HL');
    const wSlIdx = headers.indexOf('Weight_SL');

    const courses = getTabObjects_('Courses');
    const isFirstCourse = courses.length > 0 && String(courses[0].Course_ID) === String(courseId);
    const managedTypes = ['Topic', 'AO', 'Paper'];

    for (let r = values.length - 1; r >= 1; r--) {
      const rowType = String(values[r][typeIdx]);
      if (managedTypes.indexOf(rowType) > -1) {
        const rowCid = courseIdx > -1 ? String(values[r][courseIdx] || '') : '';
        if (rowCid === String(courseId) || (isFirstCourse && rowCid === '') || courseIdx === -1) {
          sheet.deleteRow(r + 1);
        }
      }
    }

    const appendGroup = function(typeName, items) {
      (items || []).forEach(function(item) {
        const code = String(item.code || '').trim();
        const label = String(item.label || '').trim();
        if (!code) return;
        const row = new Array(headers.length).fill('');
        if (idIdx > -1) row[idIdx] = 'TAX_' + Utilities.getUuid().slice(0, 6);
        if (courseIdx > -1) row[courseIdx] = courseId;
        row[typeIdx] = typeName;
        row[codeIdx] = code;
        row[labelIdx] = label || code;
        if (typeName === 'Paper') {
          if (wHlIdx > -1 && item.weightHL !== '' && item.weightHL !== undefined) row[wHlIdx] = Number(item.weightHL);
          if (wSlIdx > -1 && item.weightSL !== '' && item.weightSL !== undefined) row[wSlIdx] = Number(item.weightSL);
        }
        sheet.appendRow(row);
      });
    };

    appendGroup('Topic', taxPayload.topics);
    appendGroup('AO', taxPayload.aos);
    appendGroup('Paper', taxPayload.papers);

    return getAppData(activeClassId);
  });
}