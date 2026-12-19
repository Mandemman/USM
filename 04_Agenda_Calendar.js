// USM | File: 04_Agneda Calendar | Version: v1.2.0-beta | Updated: 2026-12-18
/**
 * UltraSuperMarkbook (USM) - Calendar Rotation Sync, Clash Check & Daily Agenda (04_Agenda_Calendar.gs)
 */

function normalizeDateStr_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val || '').trim().slice(0, 10);
}

function getAvailableCalendars() {
  assertTeacher_();
  return CalendarApp.getAllCalendars().map(c => ({
    id: c.getId(),
    name: c.getName()
  })).sort((a, b) => a.name.localeCompare(b.name));
}

function generateAgendaFromCalendar(activeClassId, startDateStr, endDateStr) {
  assertTeacher_();
  const configRows = getTabObjects_('Config');
  const config = {};
  configRows.forEach(r => { config[r.Setting_Key] = r.Value; });

  const cls = getTabObjects_('Classes').find(c => c.Class_ID === activeClassId);
  if (!cls) throw new Error('Active class not found.');

  const calId = config.Rotation_Calendar_ID;
  const blockLetter = String(cls.Block_Letter || '').toUpperCase().trim();
  if (!calId) throw new Error('Please select a Rotation Calendar in ⚙️ Settings first.');
  if (!blockLetter) throw new Error('Please set a Block Letter for this class in ⚙️ Settings first.');

  const cal = CalendarApp.getCalendarById(calId);
  if (!cal) throw new Error('Could not access the selected Rotation Calendar.');

  const [sy, sm, sd] = startDateStr.split('-').map(Number);
  const [ey, em, ed] = endDateStr.split('-').map(Number);
  const events = cal.getEvents(new Date(sy, sm - 1, sd, 0, 0, 0), new Date(ey, em - 1, ed, 23, 59, 59));

  const existingDates = new Set(
    getTabObjects_('Agenda').filter(a => a.Class_ID === activeClassId).map(a => String(a.Date))
  );

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Agenda');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const newRows = [];

  events.forEach(ev => {
    const title = ev.getTitle().trim();
    const match = title.match(/day\s*\d+\s*:\s*([a-z]+)/i);
    if (match && match[1].toUpperCase().includes(blockLetter)) {
      const dateStr = Utilities.formatDate(ev.getStartTime(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (!existingDates.has(dateStr)) {
        existingDates.add(dateStr);
        const row = new Array(headers.length).fill('');
        row[headers.indexOf('Agenda_ID')] = 'AGD-' + Utilities.getUuid().slice(0, 6).toUpperCase();
        row[headers.indexOf('Date')] = dateStr;
        row[headers.indexOf('Day_Label')] = title;
        row[headers.indexOf('Resources_JSON')] = '[]';
        row[headers.indexOf('Published')] = false;
        row[headers.indexOf('Class_ID')] = activeClassId;
        newRows.push(row);
      }
    }
  });

  if (newRows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, headers.length).setValues(newRows);
  }

  const data = getAppData(activeClassId);
  data.addedAgendaCount = newRows.length;
  return data;
}

function rescanAndShiftAgenda(activeClassId, startDateStr, endDateStr) {
  assertTeacher_();
  return withScriptLock_(() => {
    const configRows = getTabObjects_('Config');
    const config = {};
    configRows.forEach(r => { config[r.Setting_Key] = r.Value; });

    const cls = getTabObjects_('Classes').find(c => c.Class_ID === activeClassId);
    if (!cls) throw new Error('Active class not found.');

    const calId = config.Rotation_Calendar_ID;
    const blockLetter = String(cls.Block_Letter || '').toUpperCase().trim();
    if (!calId) throw new Error('Please select a Rotation Calendar in ⚙️ Settings first.');
    if (!blockLetter) throw new Error('Please set a Block Letter for this class in ⚙️ Settings first.');

    const cal = CalendarApp.getCalendarById(calId);
    if (!cal) throw new Error('Could not access the selected Rotation Calendar.');

    const [sy, sm, sd] = startDateStr.split('-').map(Number);
    const [ey, em, ed] = endDateStr.split('-').map(Number);
    const events = cal.getEvents(new Date(sy, sm - 1, sd, 0, 0, 0), new Date(ey, em - 1, ed, 23, 59, 59));

    const newSlots = [];
    const seenDates = new Set();
    events.forEach(ev => {
      const title = ev.getTitle().trim();
      const match = title.match(/day\s*\d+\s*:\s*([a-z]+)/i);
      if (match && match[1].toUpperCase().includes(blockLetter)) {
        const dateStr = Utilities.formatDate(ev.getStartTime(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
        if (!seenDates.has(dateStr)) {
          seenDates.add(dateStr);
          newSlots.push({ date: dateStr, dayLabel: title });
        }
      }
    });
    newSlots.sort((a, b) => a.date.localeCompare(b.date));

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Agenda');
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

    const existing = getTabObjects_('Agenda')
      .filter(a => a.Class_ID === activeClassId && String(a.Date) >= startDateStr)
      .sort((a, b) => String(a.Date).localeCompare(String(b.Date)));

    let shiftedCount = 0;
    for (let i = 0; i < existing.length && i < newSlots.length; i++) {
      sheet.getRange(existing[i]._row, 2, 1, 2).setValues([[newSlots[i].date, newSlots[i].dayLabel]]);
      shiftedCount++;
    }

    const extraRows = [];
    for (let i = existing.length; i < newSlots.length; i++) {
      const row = new Array(headers.length).fill('');
      row[headers.indexOf('Agenda_ID')] = 'AGD-' + Utilities.getUuid().slice(0, 6).toUpperCase();
      row[headers.indexOf('Date')] = newSlots[i].date;
      row[headers.indexOf('Day_Label')] = newSlots[i].dayLabel;
      row[headers.indexOf('Resources_JSON')] = '[]';
      row[headers.indexOf('Published')] = false;
      row[headers.indexOf('Class_ID')] = activeClassId;
      extraRows.push(row);
    }
    if (extraRows.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, extraRows.length, headers.length).setValues(extraRows);
    }

    const data = getAppData(activeClassId);
    data.shiftedCount = shiftedCount;
    return data;
  });
}

function saveAgendaItem(activeClassId, item) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Agenda');
  const data = sheet.getDataRange().getValues();

  for (let r = 1; r < data.length; r++) {
    if (data[r][0] === item.Agenda_ID) {
      sheet.getRange(r + 1, 4, 1, 4).setValues([[
        item.Topic_Title || '',
        JSON.stringify(item.resources || []),
        item.Homework || '',
        Boolean(item.Published)
      ]]);
      return getAppData(activeClassId);
    }
  }
  return getAppData(activeClassId);
}

/**
 * Copies a lesson's Topic, Resource Links, and Homework to the matching chronological lesson slot
 * of all other classes sharing the same Course_ID (leaves their dates & publish flags untouched).
 */
function copyAgendaToLinkedBlocks(activeClassId, sourceAgendaId) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Agenda');
  const allClasses = getTabObjects_('Classes');
  const srcClass = allClasses.find(c => c.Class_ID === activeClassId);
  if (!srcClass) throw new Error('Active class not found.');

  const linkedClasses = allClasses.filter(c => c.Course_ID === srcClass.Course_ID && c.Class_ID !== activeClassId);
  if (linkedClasses.length === 0) throw new Error('No other blocks are linked to this course.');

  const allAgenda = getTabObjects_('Agenda');
  const srcAgenda = allAgenda
    .filter(a => a.Class_ID === activeClassId)
    .sort((a, b) => String(a.Date).localeCompare(String(b.Date)));

  const lessonIdx = srcAgenda.findIndex(a => a.Agenda_ID === sourceAgendaId);
  if (lessonIdx === -1) throw new Error('Lesson not found.');
  const srcItem = srcAgenda[lessonIdx];

  let updatedBlocks = 0;
  linkedClasses.forEach(lc => {
    const targetAgenda = allAgenda
      .filter(a => a.Class_ID === lc.Class_ID)
      .sort((a, b) => String(a.Date).localeCompare(String(b.Date)));

    if (targetAgenda[lessonIdx]) {
      sheet.getRange(targetAgenda[lessonIdx]._row, 4, 1, 3).setValues([[
        srcItem.Topic_Title || '',
        srcItem.Resources_JSON || '[]',
        srcItem.Homework || ''
      ]]);
      updatedBlocks++;
    }
  });

  return { updatedBlocks, totalLinked: linkedClasses.length };
}

function bulkPublishAgenda(activeClassId, agendaIds, publishState) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Agenda');
  const data = sheet.getDataRange().getValues();
  const idSet = new Set(agendaIds);

  for (let r = 1; r < data.length; r++) {
    if (idSet.has(data[r][0])) {
      sheet.getRange(r + 1, 7).setValue(Boolean(publishState));
    }
  }
  return getAppData(activeClassId);
}

function checkAssessmentClashes(activeClassId, dateStr) {
  assertTeacher_();
  const cls = getTabObjects_('Classes').find(c => c.Class_ID === activeClassId);
  if (!cls || !cls.Assessment_Calendar_ID) {
    throw new Error('Please assign a Grade-Level Assessment Calendar to this class in ⚙️ Settings first.');
  }

  const cal = CalendarApp.getCalendarById(cls.Assessment_Calendar_ID);
  if (!cal) throw new Error("Could not access this class's Assessment Calendar.");

  const [y, m, d] = dateStr.split('-').map(Number);
  const targetDate = new Date(y, m - 1, d, 12, 0, 0);
  const events = cal.getEventsForDay(targetDate);

  const students = getTabObjects_('Students')
    .filter(s => s.Class_ID === activeClassId && s.Active !== false && s.Active !== 'FALSE');

  const studentMap = {};
  students.forEach(s => {
    const em = String(s.Student_Email || '').toLowerCase().trim();
    if (em) studentMap[em] = { name: s.Full_Name, email: em, events: [] };
  });

  const debugEvents = [];
  events.forEach(ev => {
    const title = ev.getTitle();
    const guests = ev.getGuestList(true);
    const guestEmails = guests.map(g => g.getEmail().toLowerCase().trim());
    debugEvents.push(`${title} (${guestEmails.length} guests)`);
    guestEmails.forEach(gEmail => {
      if (studentMap[gEmail]) studentMap[gEmail].events.push(title);
    });
  });

  const redClashes = [];
  const blueHeadsUp = [];
  Object.values(studentMap).forEach(st => {
    if (st.events.length >= 2) redClashes.push(st);
    else if (st.events.length === 1) blueHeadsUp.push(st);
  });

  return {
    calendarName: cal.getName(),
    totalEventsOnDay: events.length,
    debugEvents,
    redClashes,
    blueHeadsUp
  };
}

function postAssessmentToCalendar(activeClassId, dateStr, eventTitle, description) {
  assertTeacher_();
  const cls = getTabObjects_('Classes').find(c => c.Class_ID === activeClassId);
  if (!cls || !cls.Assessment_Calendar_ID) {
    throw new Error('Please assign a Grade-Level Assessment Calendar to this class in ⚙️ Settings first.');
  }

  const cal = CalendarApp.getCalendarById(cls.Assessment_Calendar_ID);
  if (!cal) throw new Error("Could not access this class's Assessment Calendar.");

  const students = getTabObjects_('Students')
    .filter(s => s.Class_ID === activeClassId && s.Active !== false && s.Active !== 'FALSE');
  const guestEmails = students.map(s => String(s.Student_Email || '').trim()).filter(Boolean).join(',');

  const [y, m, d] = dateStr.split('-').map(Number);
  cal.createAllDayEvent(eventTitle, new Date(y, m - 1, d, 12, 0, 0), {
    description: description || '',
    guests: guestEmails,
    sendInvites: true
  });

  return { success: true, invitedCount: guestEmails ? guestEmails.split(',').length : 0 };
}

/**
 * Optional Calendar -> Daily Agenda hook.
 * If this class has a synced Daily Agenda lesson on dateStr, adds the assessment title to it.
 */
function addAssessmentToAgendaIfExists(activeClassId, dateStr, eventTitle) {
  assertTeacher_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Agenda');
  if (!sheet) return { updated: false, message: 'Agenda tab not found.' };

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return { updated: false, message: 'No agenda dates synced yet.' };

  const headers = values[0];
  const classIdx = headers.indexOf('Class_ID');
  const dateIdx = headers.indexOf('Date');
  const topicIdx = headers.indexOf('Topic_Title');
  if (dateIdx === -1 || topicIdx === -1) return { updated: false, message: 'Agenda columns not found.' };

  const targetDate = String(dateStr || '').trim().slice(0, 10);
  for (let r = 1; r < values.length; r++) {
    const classMatches = classIdx === -1 || String(values[r][classIdx]) === String(activeClassId);
    if (classMatches && normalizeDateStr_(values[r][dateIdx]) === targetDate) {
      const existing = String(values[r][topicIdx] || '').trim();
      const tag = '📝 ' + eventTitle;
      let nextVal = tag;
      if (existing && existing.indexOf(eventTitle) === -1) {
        nextVal = tag + ' — ' + existing;
      } else if (existing) {
        nextVal = existing;
      }
      sheet.getRange(r + 1, topicIdx + 1).setValue(nextVal);
      return { updated: true, appData: getAppData(activeClassId) };
    }
  }

  return { updated: false, message: "Date not found in this class's Daily Agenda." };
}