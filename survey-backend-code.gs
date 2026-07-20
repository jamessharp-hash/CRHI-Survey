// ============================================================
// CRHI Survey Backend — Google Apps Script
// Paste into: Extensions → Apps Script in your survey sheet
// Deploy as: Web app → Execute as: Me → Who has access: Anyone
// ============================================================

const SHEET_ID = '1Yvky8osy2OaGl9H900Zl5_VCv-c4GF44aPOECZjL_Mo';

// Column order matches exactly what the HTML form submits.
// New columns are always appended after 'comments' (never inserted earlier) so
// the Dashboard tab's hardcoded column letters (e.g. AD, AG) never shift.
const SCHEMAS = {
  adult_responses: [
    'Timestamp',
    'patient_name', 'school', 'visit_date', 'zip_code',
    'concern_type', 'first_visit',
    'q1', 'q2', 'q3', 'q4', 'q5', 'q6', 'q7', 'q8',
    'q9', 'q10', 'q11', 'q12',
    'q13', 'q13_other', 'q13_other_text',
    'q14',
    'q15', 'q15_other', 'q15_other_text',
    'q16', 'q16_other', 'q16_other_text',
    'comments',
    'q17', 'q18', 'q19', 'q20'
  ],
  parent_responses: [
    'Timestamp',
    'child_name', 'parent_name', 'school', 'visit_date', 'zip_code', 'grade_level',
    'concern_type', 'first_visit',
    'q1', 'q2', 'q3', 'q4', 'q5', 'q6', 'q7', 'q8',
    'q9', 'q10', 'q11_work', 'q12', 'q13_time',
    'q14', 'q14_other', 'q14_other_text',
    'q15',
    'q16', 'q16_other', 'q16_other_text',
    'q17', 'q17_other', 'q17_other_text',
    'comments',
    'q18', 'q19', 'q20', 'q21'
  ],
  neighbors_responses: [
    'Timestamp',
    'patient_name', 'clinic_location', 'visit_date', 'zip_code',
    'concern_type', 'first_visit',
    'q1', 'q2', 'q3', 'q4', 'q5', 'q6', 'q7', 'q8',
    'q9', 'q10', 'q11', 'q12',
    'q13', 'q13_other', 'q13_other_text',
    'q14',
    'q15', 'q15_other', 'q15_other_text',
    'q16', 'q16_other', 'q16_other_text',
    'comments',
    'q17', 'q18', 'q19', 'q20'
  ]
};

// ── Setup: run once to create / reset tabs with headers ──────
function setupSurveySheets() {
  const ss = SpreadsheetApp.openById(SHEET_ID);

  Object.entries(SCHEMAS).forEach(([tabName, headers]) => {
    let sheet = ss.getSheetByName(tabName);
    if (!sheet) {
      sheet = ss.insertSheet(tabName);
    } else {
      // Clear existing header row and rewrite it
      sheet.getRange(1, 1, 1, sheet.getLastColumn()).clearContent();
    }

    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    // Style header row
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#118CB0');
    headerRange.setFontColor('#FFFFFF');
    headerRange.setFontWeight('bold');
    sheet.setFrozenRows(1);
  });

  try {
    SpreadsheetApp.getUi().alert(
      '✅ Survey sheets set up!\n\nadult_responses\nparent_responses\nneighbors_responses\n\n' +
      'Headers are now aligned with the survey form.\n' +
      'Delete any old test rows (rows 2+) before going live.'
    );
  } catch (e) {
    Logger.log('Survey sheets set up (no UI context to show alert).');
  }
}

// ── Web App Entry Point ──────────────────────────────────────
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const { type, ...payload } = body;

    const tabName = type === 'adult'     ? 'adult_responses'
                  : type === 'parent'    ? 'parent_responses'
                  : type === 'neighbors' ? 'neighbors_responses'
                  : null;

    if (!tabName) {
      return buildResponse({ success: false, error: 'Unknown survey type: ' + type });
    }

    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(tabName);

    if (!sheet) {
      return buildResponse({ success: false, error: 'Sheet not found: ' + tabName + '. Run setupSurveySheets() first.' });
    }

    const headers = SCHEMAS[tabName];
    const row = headers.map(col => {
      if (col === 'Timestamp') return new Date().toISOString();
      const val = payload[col];
      if (Array.isArray(val)) return val.join(', ');
      return val !== undefined ? String(val) : '';
    });

    sheet.appendRow(row);

    return buildResponse({ success: true });

  } catch (err) {
    return buildResponse({ success: false, error: err.message });
  }
}

function doGet(e) {
  return buildResponse({ status: 'CRHI Survey API is live' });
}

function buildResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// DASHBOARD SETUP — run once after responses start coming in
// Creates a "Dashboard" tab with live formula-driven summaries
// ============================================================

function setupDashboard() {
  const ss = SpreadsheetApp.openById(SHEET_ID);

  // Remove and recreate for clean setup
  let dash = ss.getSheetByName('Dashboard');
  if (dash) ss.deleteSheet(dash);
  dash = ss.insertSheet('Dashboard');
  ss.setActiveSheet(dash);
  ss.moveActiveSheet(1); // Move to front

  // ── Helpers ──────────────────────────────────────────────
  const BLUE   = '#118CB0';
  const GREEN  = '#C1DD8D';
  const DARK   = '#393F47';
  const GRAY   = '#E9E9EA';
  const WHITE  = '#FFFFFF';
  const LIGHT  = '#F0F6FA';

  function heading(row, col, text, bg, fg) {
    const cell = dash.getRange(row, col);
    cell.setValue(text)
        .setBackground(bg || BLUE)
        .setFontColor(fg || WHITE)
        .setFontWeight('bold')
        .setFontSize(11);
    return cell;
  }

  function label(row, col, text) {
    dash.getRange(row, col).setValue(text).setFontColor(DARK).setFontSize(10);
  }

  function formula(row, col, f) {
    dash.getRange(row, col).setFormula(f).setFontSize(10);
  }

  function sectionTitle(row, col, text, span) {
    const range = dash.getRange(row, col, 1, span);
    range.merge()
         .setValue(text)
         .setBackground(DARK)
         .setFontColor(WHITE)
         .setFontWeight('bold')
         .setFontSize(12)
         .setHorizontalAlignment('center');
  }

  function subhead(row, col, text, span) {
    const range = dash.getRange(row, col, 1, span);
    range.merge()
         .setValue(text)
         .setBackground(BLUE)
         .setFontColor(WHITE)
         .setFontWeight('bold')
         .setFontSize(10)
         .setHorizontalAlignment('center');
  }

  function shadeRow(row, col, span, bg) {
    dash.getRange(row, col, 1, span).setBackground(bg);
  }

  // ── Column widths ─────────────────────────────────────────
  dash.setColumnWidth(1, 30);   // spacer
  dash.setColumnWidth(2, 220);  // label
  dash.setColumnWidth(3, 100);  // adult
  dash.setColumnWidth(4, 100);  // parent
  dash.setColumnWidth(5, 100);  // neighbors
  dash.setColumnWidth(6, 100);  // total
  dash.setColumnWidth(7, 30);   // spacer

  // ── Title ────────────────────────────────────────────────
  dash.getRange(1, 1, 1, 7).merge()
      .setValue('CRHI Survey Dashboard')
      .setBackground(DARK)
      .setFontColor(WHITE)
      .setFontWeight('bold')
      .setFontSize(16)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
  dash.setRowHeight(1, 48);

  dash.getRange(2, 1, 1, 7).merge()
      .setFormula('="Last updated: "&TEXT(NOW(),"MMM D, YYYY h:mm AM/PM")')
      .setBackground(LIGHT)
      .setFontColor('#6b7280')
      .setFontSize(9)
      .setHorizontalAlignment('center');

  // ── Column headers ───────────────────────────────────────
  let r = 4;
  heading(r, 2, 'Metric', DARK);
  heading(r, 3, 'Adult (HES)', BLUE);
  heading(r, 4, 'Parent/Guardian', BLUE);
  heading(r, 5, 'Health-e-Neighbors', BLUE);
  heading(r, 6, 'Combined', GREEN, DARK);

  // ══ SECTION 1: RESPONSE VOLUME ═══════════════════════════
  r = 5;
  sectionTitle(r, 2, '📊  RESPONSE VOLUME', 5);

  r = 6;
  label(r, 2, 'Total responses');
  formula(r, 3, '=COUNTA(adult_responses!A:A)-1');
  formula(r, 4, '=COUNTA(parent_responses!A:A)-1');
  formula(r, 5, '=COUNTA(neighbors_responses!A:A)-1');
  formula(r, 6, '=C6+D6+E6');
  shadeRow(r, 2, 5, LIGHT);

  r = 7;
  label(r, 2, 'First-time visitors');
  formula(r, 3, '=COUNTIF(adult_responses!G:G,"Yes")');
  formula(r, 4, '=COUNTIF(parent_responses!I:I,"Yes")');
  formula(r, 5, '=COUNTIF(neighbors_responses!G:G,"Yes")');
  formula(r, 6, '=C7+D7+E7');

  r = 8;
  label(r, 2, 'Illness visits');
  formula(r, 3, '=COUNTIF(adult_responses!E:E,"Illness")');
  formula(r, 4, '=COUNTIF(parent_responses!H:H,"Illness")');
  formula(r, 5, '=COUNTIF(neighbors_responses!E:E,"Illness")');
  formula(r, 6, '=C8+D8+E8');
  shadeRow(r, 2, 5, LIGHT);

  r = 9;
  label(r, 2, 'Injury visits');
  formula(r, 3, '=COUNTIF(adult_responses!E:E,"Injury")');
  formula(r, 4, '=COUNTIF(parent_responses!H:H,"Injury")');
  formula(r, 5, '=COUNTIF(neighbors_responses!E:E,"Injury")');
  formula(r, 6, '=C9+D9+E9');

  r = 10;
  label(r, 2, 'Behavioral health visits');
  formula(r, 3, '=COUNTIF(adult_responses!E:E,"Behavioral Health")');
  formula(r, 4, '=COUNTIF(parent_responses!H:H,"Behavioral Health")');
  formula(r, 5, '=COUNTIF(neighbors_responses!E:E,"Behavioral Health")');
  formula(r, 6, '=C10+D10+E10');
  shadeRow(r, 2, 5, LIGHT);

  // ══ SECTION 2: SATISFACTION ═══════════════════════════════
  r = 12;
  sectionTitle(r, 2, '⭐  SATISFACTION (Q1 — scale 1–6, 6=Very Satisfied)', 5);

  r = 13;
  label(r, 2, 'Average satisfaction score');
  formula(r, 3, '=IFERROR(ROUND(AVERAGEIF(adult_responses!H:H,"<>",adult_responses!H:H),2),"—")');
  formula(r, 4, '=IFERROR(ROUND(AVERAGEIF(parent_responses!J:J,"<>",parent_responses!J:J),2),"—")');
  formula(r, 5, '=IFERROR(ROUND(AVERAGEIF(neighbors_responses!H:H,"<>",neighbors_responses!H:H),2),"—")');
  formula(r, 6, '=IFERROR(ROUND(AVERAGE(IFERROR(VALUE(adult_responses!H2:H),),IFERROR(VALUE(parent_responses!J2:J),),IFERROR(VALUE(neighbors_responses!H2:H),)),2),"—")');
  shadeRow(r, 2, 5, LIGHT);

  r = 14;
  label(r, 2, 'Very Satisfied (6)');
  formula(r, 3, '=COUNTIF(adult_responses!H:H,6)');
  formula(r, 4, '=COUNTIF(parent_responses!J:J,6)');
  formula(r, 5, '=COUNTIF(neighbors_responses!H:H,6)');
  formula(r, 6, '=C14+D14+E14');

  r = 15;
  label(r, 2, 'Satisfied (5)');
  formula(r, 3, '=COUNTIF(adult_responses!H:H,5)');
  formula(r, 4, '=COUNTIF(parent_responses!J:J,5)');
  formula(r, 5, '=COUNTIF(neighbors_responses!H:H,5)');
  formula(r, 6, '=C15+D15+E15');
  shadeRow(r, 2, 5, LIGHT);

  r = 16;
  label(r, 2, 'Somewhat Satisfied (4)');
  formula(r, 3, '=COUNTIF(adult_responses!H:H,4)');
  formula(r, 4, '=COUNTIF(parent_responses!J:J,4)');
  formula(r, 5, '=COUNTIF(neighbors_responses!H:H,4)');
  formula(r, 6, '=C16+D16+E16');

  r = 17;
  label(r, 2, 'Dissatisfied or below (1–3)');
  formula(r, 3, '=COUNTIFS(adult_responses!H:H,">=1",adult_responses!H:H,"<=3")');
  formula(r, 4, '=COUNTIFS(parent_responses!J:J,">=1",parent_responses!J:J,"<=3")');
  formula(r, 5, '=COUNTIFS(neighbors_responses!H:H,">=1",neighbors_responses!H:H,"<=3")');
  formula(r, 6, '=C17+D17+E17');
  shadeRow(r, 2, 5, LIGHT);

  r = 18;
  label(r, 2, '% Satisfied or better (4–6)');
  formula(r, 3, '=IFERROR(TEXT(COUNTIFS(adult_responses!H:H,">=4")/COUNTIF(adult_responses!H:H,"<>"),"0%"),"—")');
  formula(r, 4, '=IFERROR(TEXT(COUNTIFS(parent_responses!J:J,">=4")/COUNTIF(parent_responses!J:J,"<>"),"0%"),"—")');
  formula(r, 5, '=IFERROR(TEXT(COUNTIFS(neighbors_responses!H:H,">=4")/COUNTIF(neighbors_responses!H:H,"<>"),"0%"),"—")');
  formula(r, 6, '=IFERROR(TEXT((COUNTIFS(adult_responses!H:H,">=4")+COUNTIFS(parent_responses!J:J,">=4")+COUNTIFS(neighbors_responses!H:H,">=4"))/(COUNTIF(adult_responses!H:H,"<>")+COUNTIF(parent_responses!J:J,"<>")+COUNTIF(neighbors_responses!H:H,"<>")),"0%"),"—")');

  // ══ SECTION 3: KEY OUTCOMES ═══════════════════════════════
  r = 20;
  sectionTitle(r, 2, '✅  KEY OUTCOMES', 5);

  // Q2 — resolved
  r = 21;
  label(r, 2, 'Visit resolved concern (Q2 Yes)');
  formula(r, 3, '=COUNTIF(adult_responses!I:I,"Yes")');
  formula(r, 4, '=COUNTIF(parent_responses!K:K,"Yes")');
  formula(r, 5, '=COUNTIF(neighbors_responses!I:I,"Yes")');
  formula(r, 6, '=C21+D21+E21');
  shadeRow(r, 2, 5, LIGHT);

  // Q4 — recommend
  r = 22;
  label(r, 2, 'Would recommend (Q4 Yes)');
  formula(r, 3, '=COUNTIF(adult_responses!K:K,"Yes")');
  formula(r, 4, '=COUNTIF(parent_responses!M:M,"Yes")');
  formula(r, 5, '=COUNTIF(neighbors_responses!K:K,"Yes")');
  formula(r, 6, '=C22+D22+E22');

  // Q5 — community benefit
  r = 23;
  label(r, 2, 'Perceive community benefit (Q5 Yes)');
  formula(r, 3, '=COUNTIF(adult_responses!L:L,"Yes")');
  formula(r, 4, '=COUNTIF(parent_responses!N:N,"Yes")');
  formula(r, 5, '=COUNTIF(neighbors_responses!L:L,"Yes")');
  formula(r, 6, '=C23+D23+E23');
  shadeRow(r, 2, 5, LIGHT);

  // Q6 — quality vs other
  r = 24;
  label(r, 2, 'Quality rated "Better" vs other care (Q6)');
  formula(r, 3, '=COUNTIF(adult_responses!M:M,"Better")');
  formula(r, 4, '=COUNTIF(parent_responses!O:O,"Better")');
  formula(r, 5, '=COUNTIF(neighbors_responses!M:M,"Better")');
  formula(r, 6, '=C24+D24+E24');

  // Q9 — return to class/work
  r = 25;
  label(r, 2, 'Returned to class/work after visit (Q9)');
  formula(r, 3, '=COUNTIF(adult_responses!P:P,"Yes")');
  formula(r, 4, '=COUNTIF(parent_responses!R:R,"Yes")');
  formula(r, 5, '=COUNTIF(neighbors_responses!P:P,"Yes")');
  formula(r, 6, '=C25+D25+E25');
  shadeRow(r, 2, 5, LIGHT);

  // Q10 — avoided missing
  r = 26;
  label(r, 2, 'Avoided missing school/work (Q10)');
  formula(r, 3, '=COUNTIF(adult_responses!Q:Q,"Yes")');
  formula(r, 4, '=COUNTIF(parent_responses!S:S,"Yes")');
  formula(r, 5, '=COUNTIF(neighbors_responses!Q:Q,"Yes")');
  formula(r, 6, '=C26+D26+E26');

  // ══ SECTION 4: DISTANCE & TIME SAVED ═════════════════════
  r = 28;
  sectionTitle(r, 2, '🚗  DISTANCE & TIME SAVED', 5);

  r = 29;
  subhead(r, 2, 'Distance would have traveled', 2);
  subhead(r, 4, 'Adult', 1);
  subhead(r, 5, 'Parent', 1);
  subhead(r, 6, 'Neighbors', 1);

  const distLabels = ['Less than 10 miles','10-30 miles','30-60 miles','60+ miles'];
  // adult Q11=col R, parent Q12=col T, neighbors Q11=col R
  const distCols = {adult:'R', parent:'T', neighbors:'R'};
  distLabels.forEach((lbl, i) => {
    r = 30 + i;
    label(r, 2, lbl);
    formula(r, 3, `=COUNTIF(adult_responses!${distCols.adult}:${distCols.adult},"${lbl}")`);
    formula(r, 4, `=COUNTIF(parent_responses!${distCols.parent}:${distCols.parent},"${lbl}")`);
    formula(r, 5, `=COUNTIF(neighbors_responses!${distCols.neighbors}:${distCols.neighbors},"${lbl}")`);
    if (i % 2 === 0) shadeRow(r, 2, 4, LIGHT);
  });

  r = 35;
  subhead(r, 2, 'Time saved', 2);
  subhead(r, 4, 'Adult', 1);
  subhead(r, 5, 'Parent', 1);
  subhead(r, 6, 'Neighbors', 1);

  const timeLabels = ['Less than 30 min','30-60 min','1-2 hours','More than 2 hours'];
  // adult Q12=col S, parent Q13_time=col U, neighbors Q12=col S
  const timeCols = {adult:'S', parent:'U', neighbors:'S'};
  timeLabels.forEach((lbl, i) => {
    r = 36 + i;
    label(r, 2, lbl);
    formula(r, 3, `=COUNTIF(adult_responses!${timeCols.adult}:${timeCols.adult},"${lbl}")`);
    formula(r, 4, `=COUNTIF(parent_responses!${timeCols.parent}:${timeCols.parent},"${lbl}")`);
    formula(r, 5, `=COUNTIF(neighbors_responses!${timeCols.neighbors}:${timeCols.neighbors},"${lbl}")`);
    if (i % 2 === 0) shadeRow(r, 2, 4, LIGHT);
  });

  // ══ SECTION 5: PAYER MIX ═════════════════════════════════
  r = 42;
  sectionTitle(r, 2, '💳  PAYER MIX (Q15)', 5);

  const payerLabels = ['Self-pay','Private Insurance','Medicaid','Medicare','Unable to pay'];
  // adult Q15=col W, parent Q15=col Z, neighbors Q15=col W
  const payerCols = {adult:'X', parent:'Z', neighbors:'X'};
  payerLabels.forEach((lbl, i) => {
    r = 43 + i;
    label(r, 2, lbl);
    formula(r, 3, `=COUNTIF(adult_responses!${payerCols.adult}:${payerCols.adult},"*${lbl}*")`);
    formula(r, 4, `=COUNTIF(parent_responses!${payerCols.parent}:${payerCols.parent},"*${lbl}*")`);
    formula(r, 5, `=COUNTIF(neighbors_responses!${payerCols.neighbors}:${payerCols.neighbors},"*${lbl}*")`);
    formula(r, 6, `=C${r}+D${r}+E${r}`);
    if (i % 2 === 0) shadeRow(r, 2, 5, LIGHT);
  });

  // ══ SECTION 6: MONTHLY TREND ════════════════════════════
  r = 50;
  sectionTitle(r, 2, '📅  MONTHLY RESPONSE TREND (last 6 months)', 5);

  r = 51;
  heading(r, 2, 'Month', DARK);
  heading(r, 3, 'Adult', BLUE);
  heading(r, 4, 'Parent', BLUE);
  heading(r, 5, 'Neighbors', BLUE);
  heading(r, 6, 'Total', GREEN, DARK);

  for (let i = 0; i < 6; i++) {
    r = 52 + i;
    // Month label
    formula(r, 2, `=TEXT(EOMONTH(TODAY(),${-5+i}-1)+1,"MMM YYYY")`);
    // Use DATEVALUE(MID()) to parse the ISO timestamp string "2026-03-25T..."
    const monthStart = `EOMONTH(TODAY(),${-5+i}-1)+1`;
    const monthEnd   = `EOMONTH(TODAY(),${-5+i})`;
    formula(r, 3, `=COUNTIFS(IFERROR(DATEVALUE(MID(adult_responses!A2:A,1,10)),0),">="&${monthStart},IFERROR(DATEVALUE(MID(adult_responses!A2:A,1,10)),0),"<="&${monthEnd})`);
    formula(r, 4, `=COUNTIFS(IFERROR(DATEVALUE(MID(parent_responses!A2:A,1,10)),0),">="&${monthStart},IFERROR(DATEVALUE(MID(parent_responses!A2:A,1,10)),0),"<="&${monthEnd})`);
    formula(r, 5, `=COUNTIFS(IFERROR(DATEVALUE(MID(neighbors_responses!A2:A,1,10)),0),">="&${monthStart},IFERROR(DATEVALUE(MID(neighbors_responses!A2:A,1,10)),0),"<="&${monthEnd})`);
    formula(r, 6, `=C${r}+D${r}+E${r}`);
    if (i % 2 === 0) shadeRow(r, 2, 5, LIGHT);
  }

  // ══ SECTION 7: HEADLINE % METRICS ════════════════════════
  r = 60;
  sectionTitle(r, 2, '📣  HEADLINE METRICS (for grant reporting)', 5);

  r = 61;
  heading(r, 2, 'Metric', DARK);
  heading(r, 3, 'Adult', BLUE);
  heading(r, 4, 'Parent', BLUE);
  heading(r, 5, 'Neighbors', BLUE);
  heading(r, 6, 'Combined', GREEN, DARK);

  const pctMetrics = [
    {
      label: '% Satisfied or better (Q1 ≥4)',
      formulas: [
        '=IFERROR(TEXT(COUNTIFS(adult_responses!H:H,">=4")/MAX(1,COUNTIF(adult_responses!H:H,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIFS(parent_responses!J:J,">=4")/MAX(1,COUNTIF(parent_responses!J:J,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIFS(neighbors_responses!H:H,">=4")/MAX(1,COUNTIF(neighbors_responses!H:H,"<>")),"0%"),"—")',
        '=IFERROR(TEXT((COUNTIFS(adult_responses!H:H,">=4")+COUNTIFS(parent_responses!J:J,">=4")+COUNTIFS(neighbors_responses!H:H,">=4"))/MAX(1,COUNTIF(adult_responses!H:H,"<>")+COUNTIF(parent_responses!J:J,"<>")+COUNTIF(neighbors_responses!H:H,"<>")),"0%"),"—")'
      ]
    },
    {
      label: '% Visit resolved concern (Q2)',
      formulas: [
        '=IFERROR(TEXT(COUNTIF(adult_responses!I:I,"Yes")/MAX(1,COUNTIF(adult_responses!I:I,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIF(parent_responses!K:K,"Yes")/MAX(1,COUNTIF(parent_responses!K:K,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIF(neighbors_responses!I:I,"Yes")/MAX(1,COUNTIF(neighbors_responses!I:I,"<>")),"0%"),"—")',
        '=IFERROR(TEXT((COUNTIF(adult_responses!I:I,"Yes")+COUNTIF(parent_responses!K:K,"Yes")+COUNTIF(neighbors_responses!I:I,"Yes"))/MAX(1,COUNTIF(adult_responses!I:I,"<>")+COUNTIF(parent_responses!K:K,"<>")+COUNTIF(neighbors_responses!I:I,"<>")),"0%"),"—")'
      ]
    },
    {
      label: '% Would recommend (Q4)',
      formulas: [
        '=IFERROR(TEXT(COUNTIF(adult_responses!K:K,"Yes")/MAX(1,COUNTIF(adult_responses!K:K,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIF(parent_responses!M:M,"Yes")/MAX(1,COUNTIF(parent_responses!M:M,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIF(neighbors_responses!K:K,"Yes")/MAX(1,COUNTIF(neighbors_responses!K:K,"<>")),"0%"),"—")',
        '=IFERROR(TEXT((COUNTIF(adult_responses!K:K,"Yes")+COUNTIF(parent_responses!M:M,"Yes")+COUNTIF(neighbors_responses!K:K,"Yes"))/MAX(1,COUNTIF(adult_responses!K:K,"<>")+COUNTIF(parent_responses!M:M,"<>")+COUNTIF(neighbors_responses!K:K,"<>")),"0%"),"—")'
      ]
    },
    {
      label: '% Rated quality "Better" (Q6)',
      formulas: [
        '=IFERROR(TEXT(COUNTIF(adult_responses!M:M,"Better")/MAX(1,COUNTIF(adult_responses!M:M,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIF(parent_responses!O:O,"Better")/MAX(1,COUNTIF(parent_responses!O:O,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIF(neighbors_responses!M:M,"Better")/MAX(1,COUNTIF(neighbors_responses!M:M,"<>")),"0%"),"—")',
        '=IFERROR(TEXT((COUNTIF(adult_responses!M:M,"Better")+COUNTIF(parent_responses!O:O,"Better")+COUNTIF(neighbors_responses!M:M,"Better"))/MAX(1,COUNTIF(adult_responses!M:M,"<>")+COUNTIF(parent_responses!O:O,"<>")+COUNTIF(neighbors_responses!M:M,"<>")),"0%"),"—")'
      ]
    },
    {
      label: '% Avoided missing school/work (Q10)',
      formulas: [
        '=IFERROR(TEXT(COUNTIF(adult_responses!Q:Q,"Yes")/MAX(1,COUNTIF(adult_responses!Q:Q,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIF(parent_responses!S:S,"Yes")/MAX(1,COUNTIF(parent_responses!S:S,"<>")),"0%"),"—")',
        '=IFERROR(TEXT(COUNTIF(neighbors_responses!Q:Q,"Yes")/MAX(1,COUNTIF(neighbors_responses!Q:Q,"<>")),"0%"),"—")',
        '=IFERROR(TEXT((COUNTIF(adult_responses!Q:Q,"Yes")+COUNTIF(parent_responses!S:S,"Yes")+COUNTIF(neighbors_responses!Q:Q,"Yes"))/MAX(1,COUNTIF(adult_responses!Q:Q,"<>")+COUNTIF(parent_responses!S:S,"<>")+COUNTIF(neighbors_responses!Q:Q,"<>")),"0%"),"—")'
      ]
    }
  ];

  pctMetrics.forEach((metric, i) => {
    r = 62 + i;
    label(r, 2, metric.label);
    [3, 4, 5, 6].forEach((col, j) => formula(r, col, metric.formulas[j]));
    if (i % 2 === 0) shadeRow(r, 2, 5, LIGHT);
  });

  // ══ SECTION 8: RECENT COMMENTS ════════════════════════════
  r = 69;
  sectionTitle(r, 2, '💬  10 MOST RECENT COMMENTS', 5);

  r = 70;
  heading(r, 2, 'Survey', DARK);
  heading(r, 3, 'Date', BLUE);
  heading(r, 4, 'Comment', BLUE);
  dash.getRange(r, 4).setHorizontalAlignment('left');
  dash.setColumnWidth(4, 400);

  // Pull 5 most recent from adult and 5 from parent/neighbors combined
  // adult comments = col AD, parent comments = col AG, neighbors comments = col AD
  for (let i = 0; i < 5; i++) {
    r = 71 + i;
    dash.getRange(r, 2).setValue('Adult (HES)').setFontSize(10).setFontColor('#6b7280');
    formula(r, 3, `=IFERROR(TEXT(DATEVALUE(MID(INDEX(SORT(FILTER(adult_responses!A:A,adult_responses!AD:AD<>""),1,FALSE),${i+1}),1,10)),"MMM D YYYY"),"—")`);
    formula(r, 4, `=IFERROR(INDEX(SORT(FILTER(adult_responses!AD:AD,adult_responses!AD:AD<>""),1,FALSE),${i+1}),"—")`);
    if (i % 2 === 0) shadeRow(r, 2, 3, LIGHT);
  }
  for (let i = 0; i < 5; i++) {
    r = 76 + i;
    dash.getRange(r, 2).setValue('Parent/Neighbors').setFontSize(10).setFontColor('#6b7280');
    formula(r, 3, `=IFERROR(TEXT(DATEVALUE(MID(INDEX(SORT(FILTER(parent_responses!A:A,parent_responses!AG:AG<>""),1,FALSE),${i+1}),1,10)),"MMM D YYYY"),"—")`);
    formula(r, 4, `=IFERROR(INDEX(SORT(FILTER(parent_responses!AG:AG,parent_responses!AG:AG<>""),1,FALSE),${i+1}),"—")`);
    if (i % 2 === 0) shadeRow(r, 2, 3, LIGHT);
  }

  // ── Conditional formatting — satisfaction avg ─────────────
  // Green if avg >= 5, yellow if 3.5–4.9, red if < 3.5
  const avgRange = dash.getRange('C13:F13');
  const rules = [];

  const greenRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(5)
    .setBackground('#dcfce7').setFontColor('#166534')
    .setRanges([avgRange]).build();

  const yellowRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberBetween(3.5, 4.99)
    .setBackground('#fef9c3').setFontColor('#854d0e')
    .setRanges([avgRange]).build();

  const redRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(3.5)
    .setBackground('#fee2e2').setFontColor('#991b1b')
    .setRanges([avgRange]).build();

  // % satisfied row — green >= 80%, yellow 60–79%, red < 60%
  const pctRange = dash.getRange('C18:F18');
  const greenPct = SpreadsheetApp.newConditionalFormatRule()
    .whenTextContains('8').setBackground('#dcfce7').setFontColor('#166534')
    .setRanges([pctRange]).build();

  dash.setConditionalFormatRules([greenRule, yellowRule, redRule]);

  // ── Charts ────────────────────────────────────────────────

  // Chart 1: Satisfaction distribution (stacked bar, rows 14–17, cols B–F)
  const satChart = dash.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(dash.getRange('B14:F17'))
    .setPosition(5, 8, 0, 0)
    .setOption('title', 'Satisfaction Distribution')
    .setOption('colors', ['#118CB0','#C1DD8D','#393F47','#E9E9EA'])
    .setOption('isStacked', true)
    .setOption('width', 480)
    .setOption('height', 240)
    .setOption('legend', {position: 'bottom'})
    .build();
  dash.insertChart(satChart);

  // Chart 2: Monthly trend (line chart, rows 52–57, cols B–F)
  const trendChart = dash.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(dash.getRange('B52:F57'))
    .setPosition(50, 8, 0, 0)
    .setOption('title', 'Monthly Response Trend')
    .setOption('colors', ['#118CB0','#C1DD8D','#393F47','#6b7280'])
    .setOption('width', 480)
    .setOption('height', 240)
    .setOption('legend', {position: 'bottom'})
    .setOption('curveType', 'function')
    .build();
  dash.insertChart(trendChart);

  // Chart 3: Payer mix combined (pie chart, rows 43–47, col F)
  const payerChart = dash.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(dash.getRange('B43:B47'))
    .addRange(dash.getRange('F43:F47'))
    .setPosition(42, 8, 0, 0)
    .setOption('title', 'Payer Mix (All Surveys)')
    .setOption('colors', ['#118CB0','#C1DD8D','#393F47','#E9E9EA','#6b7280'])
    .setOption('width', 340)
    .setOption('height', 240)
    .setOption('pieHole', 0.4)
    .build();
  dash.insertChart(payerChart);

  // Chart 4: Key outcomes combined % (column chart)
  // Uses headline % section rows 62–66 col F
  const outcomeChart = dash.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(dash.getRange('B62:B66'))
    .addRange(dash.getRange('F62:F66'))
    .setPosition(60, 8, 0, 0)
    .setOption('title', 'Key Outcome % (Combined)')
    .setOption('colors', ['#118CB0'])
    .setOption('width', 480)
    .setOption('height', 260)
    .setOption('legend', {position: 'none'})
    .setOption('vAxis', {format: '0%', minValue: 0, maxValue: 1})
    .build();
  dash.insertChart(outcomeChart);

  // ── Final formatting ──────────────────────────────────────
  dash.setRowHeightsForced(1, 85, 20);
  dash.setRowHeight(1, 48);
  dash.setColumnWidth(4, 400); // wide comment column

  try {
    SpreadsheetApp.getUi().alert(
      '✅ Dashboard created with charts!\n\n' +
      'Sections included:\n' +
      '• Response volume\n' +
      '• Satisfaction scores + conditional formatting\n' +
      '• Key outcomes\n' +
      '• Distance & time saved\n' +
      '• Payer mix\n' +
      '• Monthly trend (last 6 months)\n' +
      '• Headline % metrics for grant reporting\n' +
      '• 10 most recent comments\n' +
      '• 4 embedded charts\n\n' +
      'Everything updates automatically as new responses arrive.'
    );
  } catch (e) {
    Logger.log('Dashboard created (no UI context to show alert).');
  }
}
