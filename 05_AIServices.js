// USM | File: 05 Ai Services | Version: v1.3.0-beta | Updated: 2026-12-18
/**
 * UltraSuperMarkbook (USM) - AI Integration & PII Anonymization Layer (05_AI_Services.gs)
 */

function extractDriveFileId_(url) {
  const match = String(url || '').match(/[-\w]{25,}/);
  return match ? match[0] : null;
}

function getAiModel_() {
  return PropertiesService.getUserProperties().getProperty('AI_MODEL') || 'gemini-3.5-flash-lite';
}

/* --- PII PSEUDONYMIZATION & RE-HYDRATION --- */

function buildPiiTokens_(fullName) {
  const tokens = [];
  const clean = String(fullName || '').trim();
  if (!clean) return tokens;

  tokens.push({ real: clean, placeholder: '[STUDENT_NAME]' });
  clean.split(/\s+/).forEach(part => {
    const p = part.replace(/[^a-zA-ZÀ-ÿ'-]/g, '');
    if (p.length >= 2 && p.toLowerCase() !== clean.toLowerCase()) {
      tokens.push({ real: p, placeholder: '[STUDENT_NAME]' });
    }
  });
  return tokens;
}

function anonymizeTextForAi_(text, tokens) {
  let out = String(text || '');
  // Scrub any email addresses or internal student IDs accidentally included in teacher notes
  out = out.replace(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi, '[EMAIL_REDACTED]');
  out = out.replace(/\bSTU-[A-Z0-9]{4,}\b/gi, '[STUDENT_ID]');
  (tokens || []).forEach(t => {
    const escaped = t.real.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    out = out.replace(new RegExp('\\b' + escaped + '\\b', 'gi'), t.placeholder);
  });
  return out;
}

function rehydrateTextFromAi_(text, fullName) {
  return String(text || '').replace(new RegExp('\\[STUDENT_NAME\\]', 'gi'), String(fullName || 'Student'));
}

function rehydrateTextFromAi_(text, fullName) {
  return String(text || '').replace(/\[STUDENT_NAME\]/gi, String(fullName || 'Student'));
}

/* --- SHARED GEMINI API CLIENT --- */

function callGeminiApi_(apiKey, payload) {
  const endpoint = 'https://generativelanguage.googleapis.com/v1beta/models/' +
    encodeURIComponent(getAiModel_()) + ':generateContent?key=' + encodeURIComponent(apiKey);
  const response = UrlFetchApp.fetch(endpoint, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const code = response.getResponseCode();
  const body = JSON.parse(response.getContentText());
  if (code !== 200) {
    throw new Error('Gemini API Error (' + code + '): ' + (body.error ? body.error.message : 'Unknown error'));
  }
  const candidate = body.candidates && body.candidates[0];
  const part = candidate && candidate.content && candidate.content.parts && candidate.content.parts[0];
  if (!part || !part.text) {
    throw new Error('Gemini API returned an empty response.');
  }
  return part.text;
}

/* --- AI ENDPOINTS --- */

/**
 * Reads a blank test PDF from Google Drive and uses Gemini to extract
 * question labels, max marks, Topic, AO, Paper, and Understandings.
 */
function parseBlankTestPdf(activeClassId, blankTestUrl) {
  assertTeacher_();
  const apiKey = PropertiesService.getUserProperties().getProperty('AI_API_KEY');
  if (!apiKey) throw new Error('No AI API key found. Add your Gemini API key in ⚙️ Settings first.');

  const fileId = extractDriveFileId_(blankTestUrl);
  if (!fileId) throw new Error('Could not find a valid Google Drive file ID in that URL.');

  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const mimeType = blob.getContentType();
  if (mimeType !== 'application/pdf') {
    throw new Error('The linked file must be a PDF (found: ' + mimeType + ').');
  }

  const cls = getTabObjects_('Classes').find(c => c.Class_ID === activeClassId);
  if (!cls) throw new Error('Active class not found.');
  const courseId = cls.Course_ID || '';
  const course = getTabObjects_('Courses').find(c => c.Course_ID === courseId) || {};
  const taxonomy = getTabObjects_('Taxonomy').filter(t => !t.Course_ID || t.Course_ID === courseId);

  const topics = taxonomy.filter(t => t.Type === 'Topic').map(t => t.Code + ' (' + t.Label + ')').join(', ');
  const aos = taxonomy.filter(t => t.Type === 'AO').map(t => t.Code).join(', ');
  const papers = taxonomy.filter(t => t.Type === 'Paper').map(t => t.Code).join(', ');

  const prompt = [
    'You are an IB ' + (course.Course_Name || 'subject') + ' assessment parser.',
    'Analyze the attached blank test PDF and extract EVERY question and sub-part (e.g., 1a, 1b, 2a(i), etc.) in order.',
    'Use ONLY these exact codes where applicable:',
    '- Topic codes: ' + (topics || 'infer short code'),
    '- AO codes: ' + (aos || 'AO1, AO2, AO3'),
    '- Paper codes: ' + (papers || '1A, 1B, 2'),
    'Return ONLY a valid JSON object with a single key "questions" containing an array of objects, each with:',
    '{ "label": "1a", "maxMarks": 2, "topic": "exact Topic Code only", "ao": "exact AO Code", "paper": "exact Paper Code", "understandings": "short comma-separated syllabus understandings tested" }'
  ].join('\n');

  const payload = {
    contents: [{
      parts: [
        { text: prompt },
        { inline_data: { mime_type: 'application/pdf', data: Utilities.base64Encode(blob.getBytes()) } }
      ]
    }],
    generationConfig: {
      responseMimeType: 'application/json',
      temperature: 0.1
    }
  };

  const text = callGeminiApi_(apiKey, payload);
  const parsed = JSON.parse(text);
  return { questions: parsed.questions || [] };
}

/**
 * Uses Gemini to draft a personalized parent/student email with student PII anonymized before dispatch.
 */
function generateAiEmailDraft(payload) {
  assertTeacher_();
  const apiKey = PropertiesService.getUserProperties().getProperty('AI_API_KEY');
  if (!apiKey) throw new Error('No AI API key found. Add your Gemini API key in ⚙️ Settings first.');

  const ctx = payload.context || {};
  const isOverall = ctx.Mode === 'Overall_Progress';
  const realStudentName = String(ctx.Student_Name || 'Student');
  const piiTokens = buildPiiTokens_(realStudentName);
  const safeNotes = anonymizeTextForAi_(payload.notes || 'None', piiTokens);

  const dataSummary = isOverall
    ? [
        'Context: Overall Course Progress Update',
        'Course / Class: ' + (ctx.Course_Name || 'Class'),
        'Student Alias: [STUDENT_NAME]',
        'Live Overall Grade: ' + (ctx.Primary_Grade || 'N/A'),
        'Target Grade: ' + (ctx.Target_Grade || 'N/A'),
        'Secondary / Best-Fit Grade: ' + (ctx.Secondary_Grade || 'Pending'),
        'Completed Assessments: ' + (ctx.Completed_Count || 0),
        'Strongest Topics: ' + (ctx.Strong_Topics || 'N/A'),
        'Topics Needing Work: ' + (ctx.Weak_Topics || 'N/A'),
        'Assessment Objective (AO) Breakdown: ' + (ctx.AO_Summary || 'N/A')
      ].join('\n')
    : [
        'Context: Single Assessment Update',
        'Course / Class: ' + (ctx.Course_Name || 'Class'),
        'Assessment: ' + (ctx.Assessment_Title || ''),
        'Student Alias: [STUDENT_NAME]',
        'Grade Achieved: ' + (ctx.Primary_Grade || 'N/A') + ' (' + (ctx.Percent || '0') + '%)',
        'Target Grade: ' + (ctx.Target_Grade || 'N/A'),
        'Strong Topics on This Test: ' + (ctx.Strong_Topics || 'N/A'),
        'Topics Needing Review: ' + (ctx.Weak_Topics || 'N/A')
      ].join('\n');

  const prompt = [
    "You are an experienced, supportive IB teacher writing an email to a student's parents (with the student CC'd).",
    'Refer to the student strictly as [STUDENT_NAME] so their real name can be inserted locally afterward.',
    'Write a natural, clear, human-sounding email—avoid robotic phrasing, clichés, or overly formal jargon.',
    'Keep it concise (2–3 short paragraphs) and actionable.',
    '',
    'STUDENT DATA (ANONYMIZED):',
    dataSummary,
    '',
    'TEACHER CUSTOMIZATION:',
    '- Tone: ' + (payload.tone || 'Supportive'),
    '- Impact / Framing: ' + (payload.impact || 'Balanced Progress'),
    '- Aim / Call to Action: ' + (payload.aim || 'Inform and Encourage'),
    '- Additional Teacher Notes: ' + safeNotes,
    '',
    'Return ONLY a valid JSON object with two string keys: "subject" and "body".',
    'Do not include a placeholder sign-off name; end with "Best regards," so the teacher\'s Gmail signature can follow.'
  ].join('\n');

  const bodyPayload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: {
      responseMimeType: 'application/json',
      temperature: 0.4
    }
  };

  const text = callGeminiApi_(apiKey, bodyPayload);
  const parsed = JSON.parse(text);
  return {
    subject: rehydrateTextFromAi_(parsed.subject || '', realStudentName),
    body: rehydrateTextFromAi_(parsed.body || '', realStudentName)
  };
}

/**
 * AI-only: Reads a Course Specification PDF from Google Drive and extracts all syllabus topics.
 */
function extractCourseTopicsFromSpec(courseId, specUrl) {
  assertTeacher_();
  if (courseId) {
    const course = getTabObjects_('Courses').find(c => c.Course_ID === courseId);
    if (!course) throw new Error('Course not found.');
  }
  const apiKey = PropertiesService.getUserProperties().getProperty('AI_API_KEY');
  if (!apiKey) throw new Error('No AI API key found. Add your Gemini API key in ⚙️ Settings first.');

  const fileId = extractDriveFileId_(specUrl);
  if (!fileId) throw new Error('Paste a valid Google Drive link to the Course Spec PDF first.');

  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  if (blob.getContentType() !== 'application/pdf') {
    throw new Error('The Course Spec file must be a PDF (found: ' + blob.getContentType() + ').');
  }

  const prompt = [
    'You are an IB curriculum parser.',
    'Analyze the attached course specification PDF and extract three lists:',
    '1. "topics": ALL syllabus topics / subtopics in order using short official codes (e.g., "A.1", "A.2", "1.1") and concise official topic names.',
    '2. "aos": Assessment Objectives (e.g., "AO1", "AO2", "AO3") with short labels, if listed in the guide.',
    '3. "papers": ALL assessment components from the Assessment Outline table (e.g., "1A", "1B", "2", "3", "IA"), including their numeric HL and SL percentage weights (0-100). If a paper is HL-only, set weightSL to 0. If the course is a single level, put the same weight in both fields.',
    'Return ONLY a valid JSON object matching this exact schema:',
    '{',
    '  "topics": [ { "code": "A.1", "label": "Kinematics" } ],',
    '  "aos": [ { "code": "AO1", "label": "Knowledge & understanding" } ],',
    '  "papers": [ { "code": "1A", "label": "Paper 1A (Multiple Choice)", "weightHL": 20, "weightSL": 20 } ]',
    '}'
  ].join('\n');

  const payload = {
    contents: [{
      parts: [
        { text: prompt },
        { inline_data: { mime_type: 'application/pdf', data: Utilities.base64Encode(blob.getBytes()) } }
      ]
    }],
    generationConfig: {
      responseMimeType: 'application/json',
      temperature: 0.1
    }
  };

  const text = callGeminiApi_(apiKey, payload);
  const parsed = JSON.parse(text);
  return {
    topics: parsed.topics || [],
    aos: parsed.aos || [],
    papers: parsed.papers || []
  };
}

function testDriveAccess() {
  assertTeacher_();
  Logger.log(DriveApp.getRootFolder().getName());
}