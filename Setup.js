/**
 * UltraSuperMarkbook (USM) - Stage 1: Database Initializer
 * Run initializeDatabase() once to build all 8 flexible tabs with starter data.
 * Safe to re-run: it will not overwrite tabs that already contain data.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('USM Admin')
    .addItem('Initialize Database', 'initializeDatabase')
    .addToUi();
}

function initializeDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const schema = {
    'Config': {
      headers: ['Setting_Key', 'Value', 'Description'],
      starterData: [
        ['Course_Name', 'IB Physics HL', 'Displayed in the app header'],
        ['Teacher_Email', Session.getActiveUser().getEmail(), 'Email with full Teacher Portal access'],
        ['Primary_Scale_Name', 'IB', 'Name of primary grading scale (e.g., IB)'],
        ['Secondary_Scale_Name', 'Nido', 'Name of local school scale (e.g., Nido)'],
        ['Global_Alert_Threshold', '4', 'Primary grade at or below which students are flagged red'],
        ['Question_Alert_Percent', '60', 'Class average % below which a question highlights red']
      ]
    },
    'Grade_Scales': {
      headers: ['Primary_Grade', 'Secondary_Grade', 'Default_Min_Percent', 'Color_Hex'],
      starterData: [
        [7, 4.0, 75, '#16a34a'],
        [6, 3.5, 65, '#22c55e'],
        [5, 3.0, 55, '#3b82f6'],
        [4, 2.5, 45, '#60a5fa'],
        [3, 2.0, 35, '#f59e0b'],
        [2, 1.5, 25, '#f97316'],
        [1, 1.0, 0,  '#ef4444']
      ]
    },
    'Taxonomy': {
      headers: ['Type', 'Code', 'Label', 'Weight_HL', 'Weight_SL'],
      starterData: [
        ['Paper', '1A', 'Paper 1A (MCQ)', 20, 20],
        ['Paper', '1B', 'Paper 1B (Data)', 20, 20],
        ['Paper', '2',  'Paper 2 (Structured)', 60, 60],
        ['AO', 'AO1', 'Demonstrate knowledge & understanding', '', ''],
        ['AO', 'AO2', 'Apply knowledge & understanding', '', ''],
        ['AO', 'AO3', 'Formulate, analyse & evaluate', '', ''],
        ['Topic', 'A.1', 'Kinematics', '', ''],
        ['Topic', 'A.2', 'Forces and Momentum', '', ''],
        ['Topic', 'A.3', 'Work, Energy and Power', '', ''],
        ['Topic', 'B.1', 'Thermal Energy Transfers', '', ''],
        ['Topic', 'C.1', 'Simple Harmonic Motion', '', '']
      ]
    },
    'Students': {
      headers: [
        'Student_ID', 'Full_Name', 'Student_Email', 'Parent_Emails',
        'Section', 'Course_Level', 'Target_Grade', 'Manual_Secondary_Override', 'Active'
      ],
      starterData: [
        ['STU-01', 'Alex Rivera', 'alex.rivera@school.edu', 'parent.rivera@email.com', 'Block A', 'HL', 6, '', true],
        ['STU-02', 'Maya Chen', 'maya.chen@school.edu', 'parent.chen@email.com', 'Block A', 'HL', 7, '', true],
        ['STU-03', 'Liam O\'Connor', 'liam.oconnor@school.edu', 'parent.oconnor@email.com', 'Block A', 'HL', 5, '', true]
      ]
    },
    'Assessments': {
      headers: [
        'Assessment_ID', 'Title', 'Date', 'Level', 'Entry_Mode',
        'Boundaries_JSON', 'Blank_Test_URL', 'Mark_Scheme_URL', 'Release_Status'
      ],
      starterData: [
        [
          'ASM-01', 'Unit A: Mechanics Test', '2026-10-15', 'L4', 'Question_By_Question',
          '{"7":75,"6":65,"5":55,"4":45,"3":35,"2":25,"1":0}',
          '', '', 'Graded_Only'
        ]
      ]
    },
    'Questions': {
      headers: ['Question_ID', 'Assessment_ID', 'Q_Label', 'Max_Marks', 'Topic_Code', 'AO_Code', 'Paper_Code'],
      starterData: [
        ['Q-01', 'ASM-01', '1',  1, 'A.1', 'AO1', '1A'],
        ['Q-02', 'ASM-01', '2',  1, 'A.2', 'AO2', '1A'],
        ['Q-03', 'ASM-01', '3a', 3, 'A.1', 'AO2', '2'],
        ['Q-04', 'ASM-01', '3b', 4, 'A.2', 'AO3', '2'],
        ['Q-05', 'ASM-01', '4',  5, 'A.3', 'AO3', '2']
      ]
    },
    'Scores': {
      headers: ['Score_ID', 'Assessment_ID', 'Question_ID', 'Student_ID', 'Marks_Awarded', 'Status', 'Comment'],
      starterData: [
        ['SCR-01', 'ASM-01', 'Q-01', 'STU-01', 1, 'Graded', ''],
        ['SCR-02', 'ASM-01', 'Q-02', 'STU-01', 1, 'Graded', ''],
        ['SCR-03', 'ASM-01', 'Q-03', 'STU-01', 2, 'Graded', ''],
        ['SCR-04', 'ASM-01', 'Q-04', 'STU-01', 2, 'Graded', ''],
        ['SCR-05', 'ASM-01', 'Q-05', 'STU-01', 3, 'Graded', ''],
        ['SCR-06', 'ASM-01', 'Q-01', 'STU-02', 1, 'Graded', ''],
        ['SCR-07', 'ASM-01', 'Q-02', 'STU-02', 1, 'Graded', ''],
        ['SCR-08', 'ASM-01', 'Q-03', 'STU-02', 3, 'Graded', ''],
        ['SCR-09', 'ASM-01', 'Q-04', 'STU-02', 4, 'Graded', ''],
        ['SCR-10', 'ASM-01', 'Q-05', 'STU-02', 4, 'Graded', ''],
        ['SCR-11', 'ASM-01', 'Q-01', 'STU-03', 1, 'Graded', ''],
        ['SCR-12', 'ASM-01', 'Q-02', 'STU-03', 0, 'Graded', ''],
        ['SCR-13', 'ASM-01', 'Q-03', 'STU-03', 1, 'Graded', ''],
        ['SCR-14', 'ASM-01', 'Q-04', 'STU-03', 1, 'Graded', ''],
        ['SCR-15', 'ASM-01', 'Q-05', 'STU-03', 2, 'Graded', '']
      ]
    },
    'Email_Templates': {
      headers: ['Template_ID', 'Context', 'Tone_Label', 'Subject_Template', 'Body_Template'],
      starterData: [
        [
          'TPL-01', 'Single_Test', 'Concern',
          '{{Course_Name}} - {{Assessment_Title}} Update for {{Student_Name}}',
          'Dear Parents and {{Student_Name}},\n\nI am writing to share an update following our recent {{Assessment_Title}}. {{Student_Name}} achieved a {{Primary_Grade}} ({{Percent}}%), which is below our target benchmark.\n\nKey areas to focus on: {{Weak_Topics}}.\n\nPlease let me know if we can schedule a quick check-in to support {{Student_Name}}.\n\nBest regards,'
        ],
        [
          'TPL-02', 'Single_Test', 'Praise',
          '{{Course_Name}} - Great work on {{Assessment_Title}}, {{Student_Name}}!',
          'Dear Parents and {{Student_Name}},\n\nI wanted to share some great news following {{Assessment_Title}}. {{Student_Name}} achieved a {{Primary_Grade}} ({{Percent}}%) and demonstrated strong understanding in {{Strong_Topics}}.\n\nKeep up the fantastic effort!\n\nBest regards,'
        ]
      ]
    }
  };

  Object.keys(schema).forEach(tabName => {
    let sheet = ss.getSheetByName(tabName);
    if (!sheet) {
      sheet = ss.insertSheet(tabName);
    }

    // Only populate if the sheet is empty
    if (sheet.getLastRow() === 0) {
      const { headers, starterData } = schema[tabName];
      sheet.getRange(1, 1, 1, headers.length)
        .setValues([headers])
        .setFontWeight('bold')
        .setBackground('#1e293b')
        .setFontColor('#ffffff');
      sheet.setFrozenRows(1);

      if (starterData.length > 0) {
        sheet.getRange(2, 1, starterData.length, headers.length).setValues(starterData);
      }
      sheet.autoResizeColumns(1, headers.length);
    }
  });

  // Remove the default empty "Sheet1" if it exists
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  Logger.log('USM Database initialized successfully.');
}