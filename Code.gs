// Run setupIcso as the owner of a new private spreadsheet.
function setupIcso() {
  const properties = PropertiesService.getScriptProperties();
  const sheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!sheet) throw new Error('Open Extensions > Apps Script from the target spreadsheet.');
  const code = properties.getProperty('ICSO_CODE') ||
    (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').toLowerCase();
  properties.setProperties({ICSO_SHEET: sheet.getId(), ICSO_CODE: code});
  console.log('Pairing code: ' + code);
}

function doPost(e) {
  let requestId = Utilities.getUuid(), stage = 'parse_request', lock;
  const respond = (ok, code, detail) => {
    const result = {ok, requestId, stage, code, detail};
    console.info(JSON.stringify({ok,requestId,stage,code}));
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  };
  try {
    const raw = e?.postData?.contents;
    if (!raw || raw.length > 800000) return respond(false, 'BAD_REQUEST');
    const request = JSON.parse(raw);
    if (!request || typeof request !== 'object') return respond(false, 'BAD_REQUEST');
    if (typeof request.requestId === 'string' && /^[a-f0-9-]{36}$/.test(request.requestId)) requestId = request.requestId;
    const {token, summary} = request;
    stage = 'verify_pairing';
    const properties = PropertiesService.getScriptProperties();
    const code = properties.getProperty('ICSO_CODE');
    if (!code || token !== code) return respond(false, 'PAIRING_MISMATCH');
    if(request.action==='probe_v2') return respond(true,'CONFIRMED',{protocol:2,receiverVersion:'2026.12.12.1'});
    stage = 'validate_summary';
    let issue = validateIcsoSummary(summary);
    let skipped = 0;
    while (issue?.section === 'mistakes' && issue.row && Array.isArray(summary.mistakes)) {
      console.warn(JSON.stringify({requestId, stage, detail: issue}));
      summary.mistakes.splice(issue.row - 1, 1);
      skipped++;
      issue = validateIcsoSummary(summary);
    }
    if (issue) return respond(false, 'INVALID_SUMMARY', issue);
    stage = 'open_spreadsheet';
    lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const book = SpreadsheetApp.openById(properties.getProperty('ICSO_SHEET'));
    let cloudResult;
    if(request.action==='sync_v2') {
      stage='sync_cloud_topics';
      cloudResult=syncIcsoCloud(book,request,properties);
      if(cloudResult.migrationRequired)return respond(false,'MIGRATION_REQUIRED',{protocol:2});
      if(!cloudResult.legacyAllowed){SpreadsheetApp.flush();consolidateParentTabs(book);return respond(true,'CONFIRMED',cloudResult);}
      delete summary.mastery; // already generated from canonical records
      cloudResult.legacyHash=Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(summary)));
      if(properties.getProperty('ICSO2_LEGACY_HASH')===cloudResult.legacyHash){delete cloudResult.legacyHash;SpreadsheetApp.flush();consolidateParentTabs(book);return respond(true,'CONFIRMED',cloudResult);}
    } else if(summary.mastery!==undefined && book.getSheetByName('_ICSO2 cloud state')) {
      return respond(false,'UPGRADE_REQUIRED'); // obsolete v2 clients cannot overwrite canonical mastery
    }
    const {chapters, mocks} = summary;
    stage = 'write_chapter_progress';
    const progress = writeIcsoTab(book, 'Chapter progress',
      ['Chapter', 'Topic', 'Completed', 'Total', 'Latest score', 'Out of', 'Open mistakes', 'Coverage'],
      chapters.map(row => [...row, row[3] ? row[2] / row[3] : '']));
    progress.setColumnWidth(2, 300);
    progress.getRange(2, 8, chapters.length, 1).setNumberFormat('0%');
    stage = 'write_mock_history';
    writeIcsoTab(book, 'Mock history', ['Date (IST)', 'Mock', 'Score', 'Out of'], mocks.map(row => [icsoIstDateTime(Date.parse(row[0])), ...row.slice(1)]));
    stage = 'write_missed_questions';
    if (summary.mistakes) {
      const review = writeIcsoTab(book, 'Missed questions',
        ['Question ID', 'Topic / source', 'Question to revisit', 'Correct answer', 'Times missed', 'Last missed (study date)'],
        summary.mistakes.slice().sort((a, b) => b[4] - a[4] || b[5] - a[5]).map(row => [...row.slice(0, 5), new Date(row[5] * 86400000).toISOString().slice(0, 10)]));
      review.setColumnWidth(2, 210).setColumnWidth(3, 490).setColumnWidth(4, 300);
      if (summary.mistakes.length) review.getRange(2, 2, summary.mistakes.length, 3).setWrap(true);
    }
    stage = 'write_parent_analytics';
    const parentMetrics = summary.analytics ? writeParentAnalytics(book, chapters, summary.analytics) : [];
    stage = 'write_icso2_mastery';
    if (summary.mastery !== undefined) writeIcso2Mastery(book, summary.mastery);
    stage = 'write_overview';
    const overview = writeParentOverview(book, summary, parentMetrics);
    writeWeeklyParentReport(book, summary, parentMetrics, skipped);
    stage = 'write_charts';
    updateIcsoCharts(book, overview, chapters, mocks);
    if (summary.analytics) updateParentCharts(book, overview);
    stage = 'flush_writes';
    overview.getRange('B13').setValue(icsoIstDateTime(Date.now()));
    SpreadsheetApp.flush();
    consolidateParentTabs(book, overview);
    SpreadsheetApp.flush();
    if(cloudResult?.legacyHash){properties.setProperty('ICSO2_LEGACY_HASH',cloudResult.legacyHash);delete cloudResult.legacyHash;}else if(!cloudResult){properties.deleteProperty('ICSO2_LEGACY_HASH');}
    return respond(true, skipped ? 'PARTIAL' : 'CONFIRMED', {skippedMistakes: skipped, masterySaved: summary.mastery !== undefined, receiverVersion: '2026.12.12.1', ...cloudResult});
  } catch (error) {
    console.error('ICSO receiver failed [' + requestId + '] at ' + stage + ': ' + error.message);
    return respond(false, stage === 'parse_request' ? 'BAD_REQUEST' : 'WRITE_FAILED');
  } finally {
    if (lock?.hasLock()) lock.releaseLock();
  }
}

function validateIcsoSummary(summary) {
  const count = n => Number.isSafeInteger(n) && n >= 0 && n <= 10000;
  const score = (n, max) => count(n) && count(max) && max > 0 && n <= max;
  const issue = (section, rule, index) => ({section, rule, row: index === undefined ? undefined : index + 1});
  if (!summary || typeof summary !== 'object') return issue('summary', 'shape');
  const {chapters, mocks, mistakes, analytics} = summary;
  if (!Array.isArray(chapters) || chapters.length !== 12) return issue('chapters', 'row_count');
  for (const [i, row] of chapters.entries()) {
    if (!Array.isArray(row) || row.length !== 7 || row[0] !== i + 1) return issue('chapters', 'shape', i);
    if (typeof row[1] !== 'string' || !/^[\p{L}\p{N}][^\r\n]{0,119}$/u.test(row[1])) return issue('chapters', 'title', i);
    if (!count(row[2]) || !count(row[3]) || row[2] > row[3] || !count(row[6])) return issue('chapters', 'counts', i);
    if (!(row[4] === null && row[5] === null) && !score(row[4], row[5])) return issue('chapters', 'score', i);
  }
  if (!Array.isArray(mocks) || mocks.length > 100) return issue('mocks', 'row_count');
  for (const [i, row] of mocks.entries()) {
    if (!Array.isArray(row) || row.length !== 4) return issue('mocks', 'shape', i);
    if (typeof row[0] !== 'string' || !/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$/.test(row[0])) return issue('mocks', 'date', i);
    if (!/^(Reserved mock|Mock) [1-9]\d?$/.test(row[1])) return issue('mocks', 'label', i);
    if (!score(row[2], row[3])) return issue('mocks', 'score', i);
  }
  if (mistakes !== undefined) {
    if (!Array.isArray(mistakes) || mistakes.length > 500 || !Number.isSafeInteger(summary.mistakeTotal) ||
        summary.mistakeTotal < mistakes.length) return issue('mistakes', 'row_count');
    for (const [i, row] of mistakes.entries()) {
      if (!Array.isArray(row) || row.length !== 6) return issue('mistakes', 'shape', i);
      if (typeof row[0] !== 'string' || !/^(?:[qrm]:\d+:\d+|p:\d+|t:\d+:\d+:\d+)$/.test(row[0])) return issue('mistakes', 'question_id', i);
      if ([160, 800, 300].some((max, field) => typeof row[field + 1] !== 'string' ||
          row[field + 1].length > max)) return issue('mistakes', 'text', i);
      if (!Number.isSafeInteger(row[4]) || row[4] <= 0) return issue('mistakes', 'count', i);
      if (!Number.isSafeInteger(row[5]) || row[5] < 0 || row[5] > 100000) return issue('mistakes', 'date', i);
    }
  }
  if (summary.recovery !== undefined &&
      (!Array.isArray(summary.recovery) || summary.recovery.length !== 4 ||
       !summary.recovery.every(count) || summary.recovery[3] > summary.recovery[2])) return issue('recovery', 'counts');
  if (!validParentAnalytics(analytics)) return issue('analytics', 'activity_or_chapter_counts');
  if (summary.mastery !== undefined) {
    const masteryIssue = validateIcso2Mastery(summary.mastery);
    if (masteryIssue) return masteryIssue;
  }
  return null;
}

function writeIcsoTab(book, name, labels, rows) {
  const tab = book.getSheetByName(name) || book.insertSheet(name);
  const values = [labels, ...rows.map(row => row.map(sheetCell))];
  const previousRows = tab.getLastRow();
  // New Sheets typically start with 1,000 rows. History can grow to 4,200.
  if (tab.getMaxRows() < values.length) tab.insertRowsAfter(tab.getMaxRows(), values.length - tab.getMaxRows());
  if (tab.getMaxColumns() < labels.length) tab.insertColumnsAfter(tab.getMaxColumns(), labels.length - tab.getMaxColumns());
  tab.getRange(1, 1, values.length, labels.length).setValues(values);
  if (previousRows > values.length) {
    tab.getRange(values.length + 1, 1, previousRows - values.length, labels.length).clearContent();
  }
  tab.setHiddenGridlines(true).setFrozenRows(1);
  tab.setRowHeight(1, 40);
  tab.getRange(1, 1, 1, labels.length).setBackground('#17324D').setFontColor('#FFFFFF')
    .setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');
  if (rows.length) {
    const background = rows.map((row, index) => labels.map((label, column) => {
      const value = row[column];
      if ((label === 'Open mistakes' || label === 'Open chapter mistakes' || label === 'Times missed') && value > 0) return '#FFF1DA';
      if (label === 'Suggested action') return value === 'Review and retry' ? '#FFF1DA' :
        value === 'Maintain with practice' ? '#DFF5EB' : '#E8F0FF';
      return index % 2 ? '#EFF5FA' : '#FFFFFF';
    }));
    tab.getRange(2, 1, rows.length, labels.length).setBackgrounds(background)
      .setFontColor('#17324D').setVerticalAlignment('middle');
  }
  return tab;
}

function sheetCell(value) {
  return typeof value === 'string' && /^[\s\uFEFF]*[=+@-]/.test(value) ? "'" + value : value ?? '';
}

function updateIcsoCharts(book, overview, chapters, mocks) {
  const chaptersTab = book.getSheetByName('Chapter progress');
  const history = book.getSheetByName('Mock history');
  const completion = [['Chapter', 'Completed', 'Remaining'], ...chapters.map(row =>
    [row[1], row[2], row[3] - row[2]])];
  const trend = [['Attempt (oldest first)', 'Score (%)'], ...mocks.slice().reverse().map((row, index) =>
    [String(index + 1) + ' · ' + row[1], Math.round(100 * row[2] / row[3])])];
  const chapterRange = chaptersTab.getRange(1, 9, completion.length, 3);
  chapterRange.setValues(completion.map(row => row.map(sheetCell)));
  chaptersTab.hideColumns(9, 3);
  history.getRange(1, 6, 101, 2).clearContent();
  const trendRange = history.getRange(1, 6, Math.max(2, trend.length), 2);
  trendRange.setValues(trend.length === 1 ? [...trend, ['No mock attempts', '']] : trend);
  history.hideColumns(6, 2);
  setIcsoChart(overview, 'Lesson completion by chapter', Charts.ChartType.BAR, chapterRange, 30,
    {isStacked: true, colors: ['#2563eb', '#dbeafe'], legend: {position: 'top'}, height: 450});
  setIcsoChart(overview, 'Mock score trend (%)', Charts.ChartType.LINE, trendRange, 51,
    {pointSize: 5, colors: ['#0f766e'], legend: {position: 'none'},
      vAxis: {viewWindow: {min: 0, max: 100}}, height: 330});
}

function setIcsoChart(tab, title, type, range, row, options) {
  const chart = tab.getCharts().find(candidate => candidate.getOptions().get('title') === title);
  const builder = (chart ? chart.modify().clearRanges() : tab.newChart())
    .setChartType(type).addRange(range).setNumHeaders(1).setPosition(row, 1, 0, 0)
    .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.IGNORE_ROWS)
    .setOption('title', title).setOption('width', 800);
  for (const [key, value] of Object.entries(options)) builder.setOption(key, value);
  if (chart) tab.updateChart(builder.build());
  else tab.insertChart(builder.build());
}

function validParentAnalytics(analytics) {
  if (analytics === undefined) return true;
  const rowOfCounts = row => Array.isArray(row) && row.length === 6 &&
    row.every(value => Number.isSafeInteger(value) && value >= 0 && value <= 100000);
  return analytics && Array.isArray(analytics.chapterStats) && analytics.chapterStats.length === 12 &&
    analytics.chapterStats.every((row, index) => rowOfCounts(row) && row[0] === index + 1 &&
      row[2] <= row[1] && row[4] <= row[3]) &&
    Array.isArray(analytics.activity) && analytics.activity.length === 30 &&
    analytics.activity.every((row, index) => rowOfCounts(row) &&
      (!index || row[0] === analytics.activity[index - 1][0] + 1) &&
      row[4] <= row[3] && row[3] + row[5] <= row[2]);
}

function parentPercent(correct, attempts) {
  return attempts ? Math.round(100 * correct / attempts) : '';
}

function writeParentAnalytics(book, chapters, analytics) {
  const {chapterStats, activity} = analytics;
  const focus = chapters.map((chapter, index) => {
    const [id, first, correct, review, recalled, assisted] = chapterStats[index];
    // Five attempts provide a minimum evidence threshold for the suggested focus.
    const action = chapter[6] || (first >= 5 && correct / first < 0.7) ? 'Review and retry' :
      chapter[2] < chapter[3] ? 'Continue lessons' : 'Maintain with practice';
    return [id, chapter[1], chapter[2], chapter[3], chapter[6], first,
      parentPercent(correct, first), review, parentPercent(recalled, review), assisted, action];
  });
  const priorities = focus.slice().sort((a, b) =>
    Number(b[10] === 'Review and retry') - Number(a[10] === 'Review and retry') || b[4] - a[4] || a[0] - b[0]);
  const focusTab = writeIcsoTab(book, 'Chapter focus',
    ['Chapter', 'Topic', 'Completed', 'Total', 'Open chapter mistakes', 'Unaided first attempts',
      'First accuracy (%)', 'Unaided review attempts', 'Review accuracy (%)', 'Assisted attempts', 'Suggested action'], priorities);
  focusTab.setColumnWidth(2, 260).setColumnWidth(11, 170);
  const daily = activity.map(([day, sessions, answers, first, right, review]) =>
    [new Date(day * 86400000).toISOString().slice(0, 10), sessions, answers, first,
      parentPercent(right, first), review]);
  writeIcsoTab(book, 'Study activity',
    ['Legacy study date (UTC bucket)', 'Completed coach sessions', 'Recorded answers', 'Unaided first attempts',
      'First accuracy (%)', 'Unaided review attempts'], daily);
  const week = activity.slice(-7);
  const activeDays = week.filter(row => row[1] || row[2]).length;
  const sessions = week.reduce((sum, row) => sum + row[1], 0);
  const [first, correct] = chapterStats.reduce(([total, right], row) => [total + row[1], right + row[2]], [0, 0]);
  return [
    ['Focus chapters', priorities.filter(row => row[10] === 'Review and retry').slice(0, 3).map(row => row[1]).join(' · ') || 'No review priority yet'],
    ['Active days (last 7 days)', activeDays],
    ['Coach sessions (last 7 days)', sessions],
    ['Unaided first accuracy', first ? parentPercent(correct, first) + '% (' + correct + '/' + first + ')' : 'No attempts yet']
  ];
}

function updateParentCharts(book, overview) {
  const activity = book.getSheetByName('Study activity');
  const focus = book.getSheetByName('Chapter focus');
  const focusRows = focus.getRange(2, 2, 12, 4).getValues();
  const values = [['Chapter', 'Open chapter mistakes'], ...focusRows.map(row => [row[0], row[3]])];
  const mistakeRange = focus.getRange(1, 13, values.length, 2);
  mistakeRange.setValues(values.map(row => row.map(sheetCell)));
  focus.hideColumns(13, 2);
  setIcsoChart(overview, 'Daily study activity (30 days)', Charts.ChartType.COLUMN, activity.getRange(1, 1, 31, 3), 67,
    {colors: ['#2563eb', '#0f766e'], legend: {position: 'top'}, height: 330});
  setIcsoChart(overview, 'Open mistakes by chapter', Charts.ChartType.BAR, mistakeRange, 84,
    {colors: ['#b45309'], legend: {position: 'none'}, height: 430});
}

function writeParentOverview(book, summary, parentMetrics) {
  const {chapters, mocks} = summary;
  const metrics = Object.fromEntries(parentMetrics);
  const tab = book.getSheetByName('Parent update') || book.getSheetByName('Overview') || book.insertSheet('Parent update');
  if (tab.getName() !== 'Parent update') tab.setName('Parent update');
  tab.setHiddenGridlines(true).setTabColor('#17324D');
  tab.setFrozenRows(0);
  tab.setColumnWidths(1, 8, 100);
  const layout = tab.getRange('A1:H29');
  const previousSync = tab.getRange('A13').getValue() === 'Last synced (IST)' ? tab.getRange('B13').getValue() : '';
  layout.breakApart().clearContent().clearFormat().setBackground('#F1F5F9').setFontColor('#17324D');
  tab.setRowHeight(1, 44);
  tab.setRowHeight(5, 38);
  tab.setRowHeight(9, 37);
  tab.setRowHeight(10, 32);

  const title = tab.getRange('A1:H1').merge();
  title.setValue('ICSO parent dashboard').setBackground('#17324D').setFontColor('#FFFFFF')
    .setFontSize(20).setFontWeight('bold').setVerticalAlignment('middle');
  const completed = chapters.reduce((sum, row) => sum + row[2], 0);
  const total = chapters.reduce((sum, row) => sum + row[3], 0);
  const coverage = total ? Math.round(100 * completed / total) : 0;
  const cards = [
    ['Lessons completed', completed + ' / ' + total + ' (' + coverage + '%)', '#E8F0FF'],
    ['Active days · last 7', metrics['Active days (last 7 days)'] === undefined ? 'Awaiting activity data' :
      metrics['Active days (last 7 days)'] + ' / 7 days', '#DFF5EB'],
    ['Unaided first accuracy', metrics['Unaided first accuracy'] ?? 'Awaiting practice data', '#ECEDFC'],
    ['Open missed questions', summary.mistakeTotal ?? 'Awaiting review data', '#FFF1DA']
  ];
  cards.forEach(([label, value, color], index) => {
    const column = index * 2 + 1;
    tab.getRange(4, column, 1, 2).merge().setValue(label).setBackground(color).setFontWeight('bold').setWrap(true);
    tab.getRange(5, column, 1, 2).merge().setValue(value).setBackground(color)
      .setFontSize(16).setFontWeight('bold').setVerticalAlignment('middle');
  });
  const priority = metrics['Focus chapters'];
  const hasPriority = priority && priority !== 'No review priority yet';
  tab.getRange('A8:H8').merge().setValue('What to do next').setBackground('#17324D')
    .setFontColor('#FFFFFF').setFontWeight('bold');
  tab.getRange('A9:H9').merge().setValue(sheetCell(hasPriority ? 'Review first: ' + priority :
    'Continue the next unfinished lesson and try a short unaided practice set.'))
    .setBackground('#FFF1DA').setWrap(true).setFontWeight('bold');
  tab.getRange('A10:H10').merge().setValue(hasPriority ?
    'Open Missed questions. Ask Evan to explain one answer, then retry it without hints.' :
    'Use Chapter focus to see which topics have enough practice results to guide review.').setWrap(true);
  tab.getRange('A12:H12').merge().setValue(mocks.length ?
    'Latest mock: ' + mocks[0][2] + ' / ' + mocks[0][3] :
    'Mock scores appear after the first completed mock.').setFontWeight('bold');
  tab.getRange('A13:E14').setValues([
    ['Last synced (IST)', previousSync, '', '', ''],
    ['Receiver version', '2026.12.12.1', '', 'Review items shown', summary.mistakes?.length ?? '']
  ]).setFontSize(10);
  tab.getRange('B13:C13').merge();
  const mastery = summary.mastery?.topics || [];
  let topicSummary = 'Syllabus topic progress will appear after the first topic sync.';
  if (mastery.length) {
    const modern = mastery[0].length === 26;
    const learnedIndex = modern ? 14 : 11, masteredIndex = modern ? 20 : 14;
    const statusIndex = modern ? 11 : 10, dueIndex = modern ? 23 : 17;
    const today = Math.floor(Date.now() / 86400000);
    const due = mastery.filter(row => Number.isInteger(row[dueIndex]) && row[dueIndex] <= today).length;
    const toRetry = mastery.filter(row => row[statusIndex] === 'Needs remediation').length;
    const masteredCount = mastery.filter(row => row[masteredIndex] === true &&
      !(Number.isInteger(row[dueIndex]) && row[dueIndex] <= today)).length;
    const learned = mastery.filter(row => row[learnedIndex] === true).length;
    topicSummary = 'Syllabus topics: ' + learned + '/' + mastery.length + ' learned · ' + masteredCount +
      ' mastered · ' + due + ' review due · ' + toRetry + ' to retry';
  }
  tab.getRange('A15:H15').merge().setValue(topicSummary).setWrap(true).setFontWeight('bold')
    .setBackground('#DFF5EB');
  return tab;
}

function writeWeeklyParentReport(book, summary, parentMetrics, skipped) {
  const metrics = Object.fromEntries(parentMetrics);
  const week = summary.analytics?.activity.slice(-7);
  const totals = week?.reduce(([attempts, correct], row) => [attempts + row[3], correct + row[4]], [0, 0]);
  const recovery = summary.recovery;
  const priority = metrics['Focus chapters'] || 'Review Chapter focus for current priorities';
  const rows = [
    ['Practise next', priority],
    ['At-home review', 'Work through one example, then ask Evan to try the question without hints. Check a fresh question on a later day.'],
    ['Active days', metrics['Active days (last 7 days)'] ?? 'Awaiting activity data'],
    ['Completed coach sessions', metrics['Coach sessions (last 7 days)'] ?? 'Awaiting activity data'],
    ['Unaided first attempts', totals?.[0] ? totals[1] + ' correct / ' + totals[0] + ' attempted (' +
      parentPercent(totals[1], totals[0]) + '%)' : 'No qualifying attempts in this window'],
    ['Concepts needing retry', recovery?.[0] ?? 'Awaiting recovery data'],
    ['Corrected, awaiting fresh recall', recovery?.[1] ?? 'Awaiting recovery data'],
    ['Recalled unaided in last 7 days', recovery?.[3] ?? 'Awaiting recovery data'],
    ['Report completeness', skipped ? skipped + ' missed-question rows could not be shown. Other progress was saved.' :
      'All received rows were accepted.'],
    ['Updated (IST)', icsoIstDateTime(Date.now())]
  ];
  const tab = book.getSheetByName('Parent update');
  if (!tab) throw new Error('Parent update sheet was not created');
  tab.getRange('A17:H17').merge().setValue('This week · parent update').setBackground('#17324D')
    .setFontColor('#FFFFFF').setFontWeight('bold');
  tab.getRange(18, 1, rows.length, 2).setValues(rows.map(row => row.map(sheetCell)));
  tab.getRange(18, 1, rows.length, 2).setBackgrounds(rows.map((_, i) =>
    [i < 2 ? '#FFF1DA' : (i % 2 ? '#EFF5FA' : '#FFFFFF'), i < 2 ? '#FFF1DA' : (i % 2 ? '#EFF5FA' : '#FFFFFF')]))
    .setFontColor('#17324D').setVerticalAlignment('middle');
  tab.getRange(18, 2, rows.length, 1).setWrap(true);
  tab.getRange('A29:H29').merge().setValue('Supporting reports are kept in this workbook and hidden to keep the parent view simple.')
    .setFontSize(9).setFontColor('#64748B').setWrap(true);
  tab.setColumnWidth(1, 230).setColumnWidth(2, 465);
  tab.setRowHeight(17, 32);
  tab.setRowHeights(18, rows.length, 30);
  tab.setRowHeight(19, 54);
}

function consolidateParentTabs(book, preferredTab) {
  let parentTab = preferredTab || book.getSheetByName('Parent update') || book.getSheetByName('Overview');
  if (!parentTab) {
    parentTab = book.insertSheet('Parent update');
    parentTab.getRange('A1:H1').merge().setValue('ICSO parent update').setBackground('#17324D')
      .setFontColor('#FFFFFF').setFontSize(20).setFontWeight('bold');
    parentTab.getRange('A3:H3').merge().setValue('Your parent report will appear after the first full study sync. Topic sync alone does not transfer unfinished quizzes or legacy lesson and exam progress.')
      .setWrap(true).setFontColor('#475569');
    parentTab.getRange('A5:B5').setValues([['Last synced (IST)', icsoIstDateTime(Date.now())]]);
    parentTab.setColumnWidths(1, 8, 110);
    parentTab.setRowHeight(1, 44);
    parentTab.setRowHeight(3, 54);
  }
  if (parentTab.getName() !== 'Parent update') parentTab.setName('Parent update');
  parentTab.showSheet();
  book.setActiveSheet(parentTab);
  for (const tab of book.getSheets()) {
    if (tab.getSheetId() !== parentTab.getSheetId() && !tab.isSheetHidden()) tab.hideSheet();
  }
}


// ICSO2 reporting schema v1. No changes to the legacy 12-chapter protocol.
function validateIcso2Mastery(m) {
  const bad=(rule,index)=>({section:'mastery',rule,row:index===undefined?undefined:index+1});
  const integer=(x,min,max)=>Number.isSafeInteger(x)&&x>=min&&x<=max;
  const text=(x,max)=>typeof x==='string'&&x.length>0&&x.length<=max;
  const states=['Not started','Learning','Needs remediation','Recall scheduled','Mastered','Revision due'];
  const sections=['Logical reasoning','Computer science','AI, robotics & IT','Achievers'];
  if(!m||m.version!==1||!integer(m.day,0,100000)||!Array.isArray(m.topics)||m.topics.length!==70||!Array.isArray(m.history)||m.history.length>4200)return bad('schema');
  const width=m.topics[0]?.length;if(width!==20&&width!==26)return bad('topic_width');
  if(!m.topics.every(r=>Array.isArray(r)&&r.length===width))return bad('mixed_topic_schema');
  const ids=new Map();
  for(const [i,r] of m.topics.entries()){
    if(r[0]!=='T'+String(i+1).padStart(3,'0'))return bad('topic_id',i);
    if(!['5','6','5/6','6/5'].includes(r[1])||!sections.includes(r[2]))return bad('topic_class_section',i);
    if(width===20){
      if(![3,4,5,6,7,8,9,18].every(j=>text(r[j],j===6?2000:1000)))return bad('topic_text',i);
      if(!states.includes(r[10])||!r.slice(11,17).every(x=>typeof x==='boolean')||!(r[17]===null||integer(r[17],0,100000))||!integer(r[19],0,60))return bad('topic_progress',i);
      if((r[14]&&!r[13])||(r[13]&&r[17]===null)||(r[10]==='Mastered'&&(!r[14]||r[17]<=m.day))||(r[10]==='Revision due'&&(r[17]===null||r[17]>m.day)))return bad('topic_consistency',i);
      ids.set(r[0],{count:r[19],seen:0});
    }else{
      if(![3,4,5,6,7,8,9,10,24].every(j=>text(r[j],j===6?2000:1000)))return bad('topic_text',i);
      const flags=[12,14,15,16,17,18,19,20,21,22];
      if(!states.includes(r[11])||!flags.every(j=>typeof r[j]==='boolean')||!(r[13]===''||integer(r[13],0,1))||!(r[23]===null||integer(r[23],0,100000))||!integer(r[25],0,60))return bad('topic_progress',i);
      if(r[20]&&(!r[19]||!r[16]||!r[17]||!r[18]||r[23]===null))return bad('mastery_evidence',i);
      if(r[19]&&(!r[15]||!r[16]||!r[17]||!r[18]||r[23]===null))return bad('assessment_evidence',i);
      if(r[11]==='Mastered'&&(!r[20]||r[23]<=m.day))return bad('mastered_status',i);
      if(r[11]==='Revision due'&&(r[23]===null||r[23]>m.day))return bad('due_status',i);
      ids.set(r[0],{count:r[25],seen:0});
    }
  }
  const totals={diagnostic:[1],practice:[1],independent:[2],assessment:[2,5],recall:[1,3],challenge:[3],elimination:[1]};
  for(const [i,r] of m.history.entries()){
    if(!Array.isArray(r)||r.length!==7||!ids.has(r[0]))return bad('attempt_shape',i);
    const entry=ids.get(r[0]);
    if(r[1]!==++entry.seen||!/^[0-9]{4}-[0-9]{2}-[0-9]{2}$/.test(r[2])||!totals[r[3]]||!totals[r[3]].includes(r[5])||!integer(r[4],0,r[5])||typeof r[6]!=='boolean')return bad('attempt_values',i);
  }
  if([...ids.values()].some(x=>x.count!==x.seen))return bad('attempt_count');
  if(m.memory!==undefined){
    if(!Array.isArray(m.memory)||m.memory.length!==70)return bad('memory_rows');
    for(const [i,r] of m.memory.entries())if(!Array.isArray(r)||r.length!==13||r[0]!=='T'+String(i+1).padStart(3,'0')||typeof r[1]!=='string'||r[1].length>160||!['5','6','5/6','6/5'].includes(r[2])||!sections.includes(r[3])||!integer(r[4],1,100)||!integer(r[5],0,r[4])||!integer(r[6],0,r[4])||!integer(r[7],0,r[4])||!integer(r[8],0,4)||!integer(r[9],0,100000)||typeof r[10]!=='boolean'||!(r[11]===''||/^\d{4}-\d\d-\d\d$/.test(r[11]))||!(r[12]===null||integer(r[12],0,100000)))return bad('memory_row',i);
  }
  if(m.analytics!==undefined){
    if(!Array.isArray(m.analytics)||m.analytics.length>1000)return bad('analytics_rows');
    const modes=['diagnostic','practice','independent','assessment','recall','challenge','elimination'];
    for(const [i,r] of m.analytics.entries())if(!Array.isArray(r)||r.length!==13||!ids.has(r[0])||typeof r[1]!=='string'||r[1].length>160||typeof r[2]!=='string'||r[2].length>80||!/^\d{4}-\d\d-\d\d$/.test(r[3])||!modes.includes(r[4])||!integer(r[5],0,5)||!integer(r[6],1,5)||r[5]>r[6]||typeof r[7]!=='boolean'||typeof r[8]!=='string'||r[8].length>20||!integer(r[9],0,r[6])||!integer(r[10],0,r[6])||!integer(r[11],0,r[6])||!integer(r[12],0,r[6]*4))return bad('analytics_row',i);
  }
  if(m.mistakes!==undefined){
    if(!Array.isArray(m.mistakes)||m.mistakes.length>500)return bad('mistake_rows');
    const types=['unclassified','didnt_know','confused','misread','calculation','careless','overconfident','lucky_guess'];
    for(const [i,r] of m.mistakes.entries())if(!Array.isArray(r)||r.length!==11||!ids.has(r[0])||typeof r[1]!=='string'||r[1].length>160||typeof r[2]!=='string'||r[2].length>180||typeof r[3]!=='string'||r[3].length>1000||typeof r[4]!=='string'||r[4].length>400||typeof r[5]!=='string'||r[5].length>400||!types.includes(r[6])||!integer(r[7],0,2)||!/^\d{4}-\d\d-\d\d$/.test(r[8])||!integer(r[9],1,100000)||!['Open','Reviewed'].includes(r[10]))return bad('mistake_row',i);
  }
  return null;
}

function writeIcso2Mastery(book,m) {
  const date=day=>day===null?'':new Date(day*86400000).toISOString().slice(0,10);
  const rows=m.topics,nowDay=Math.floor(Date.now()/86400000),legacy=rows[0]?.length===20;
  if(legacy){
    const status=r=>r[17]!==null&&r[17]<=nowDay?'Revision due':r[10];
    const mastered=r=>r[14]&&status(r)==='Mastered';
    const fresh=r=>mastered(r)&&r[15]&&r[16];
    const topics=writeIcsoTab(book,'ICSO2 Topic mastery',['Topic ID','Class','Section','Syllabus topic','Chapter','Lesson','Concept','Practice IDs','Assessment IDs','Recall ID','Status','Learned','Practice passed','Assessment passed','Mastery achieved','Fresh assessment','Fresh recall','Next review (UTC)','Official source','Recorded attempts'],rows.map(r=>[...r.slice(0,10),status(r),...r.slice(11,17),date(r[17]),r[18],r[19]]));
    topics.setColumnWidth(4,270).setColumnWidth(5,240).setColumnWidth(6,260).setColumnWidth(7,440).setColumnWidth(11,155).setColumnWidth(19,340);
    topics.getRange(2,4,rows.length,4).setWrap(true);
    const names=new Map(rows.map(r=>[r[0],r[3]]));
    const history=writeIcsoTab(book,'ICSO2 Assessment history',['Topic ID','Topic','Local attempt sequence','Study date (UTC)','Mode','Score','Out of','Fresh question set'],m.history.map(r=>[r[0],names.get(r[0]),...r.slice(1)]));history.setColumnWidth(2,280);
    const queue=rows.filter(r=>['Revision due','Needs remediation'].includes(status(r))).sort((a,b)=>(a[17]??0)-(b[17]??0)||a[0].localeCompare(b[0]));
    const revision=writeIcsoTab(book,'ICSO2 Revision queue',['Topic ID','Topic','Class','Section','Status','Due (UTC)','Suggested action'],queue.map(r=>[r[0],r[3],r[1],r[2],status(r),date(r[17]),status(r)==='Revision due'?'Try delayed recall / spaced revision':'Relearn and retry the independent assessment']));
    revision.setColumnWidth(2,285).setColumnWidth(7,360);
    const independent=m.history.filter(r=>r[3]==='assessment'),attempts=independent.reduce((s,r)=>s+r[5],0),correct=independent.reduce((s,r)=>s+r[4],0);
    const overview=writeIcsoTab(book,'ICSO2 Overview',['Metric','Value'],[['Mapped syllabus topic groups',rows.length+' / 70'],['Topics learned',rows.filter(r=>r[11]).length],['Topics with passed assessment',rows.filter(r=>r[13]).length],['Currently mastered',rows.filter(mastered).length],['Mastered with fresh assessment and recall',rows.filter(fresh).length],['Revision due',rows.filter(r=>status(r)==='Revision due').length],['Needs remediation',rows.filter(r=>status(r)==='Needs remediation').length],['Independent assessment accuracy (recorded attempts)',attempts?correct+' / '+attempts+' ('+Math.round(100*correct/attempts)+'%)':'No attempts'],['Report scope','Legacy ICSO2 topic reporting; upgrade to the mastery learning schema for richer evidence.'],['Last mastery sync (IST)',icsoIstDateTime(Date.now())]]);
    overview.setColumnWidth(1,350).setColumnWidth(2,520).setTabColor('#0F766E');overview.getRange(2,2,overview.getLastRow()-1,1).setWrap(true);
    return;
  }
  const status=r=>r[11]==='Needs remediation'?'Needs remediation':r[23]!==null&&r[23]<=nowDay?'Revision due':r[11];
  const mastered=r=>r[20]&&status(r)==='Mastered';
  const fresh=r=>r[20]&&r[21]&&r[22]&&status(r)==='Mastered';
  const topics=writeIcsoTab(book,'ICSO2 Topic mastery',[
    'Topic ID','Class','Section','Syllabus topic','Chapter','Lesson','Concept','Diagnostic and guided practice IDs','Independent practice IDs','Mastery assessment IDs','Delayed recall IDs','Status','Diagnostic complete','Diagnostic score (0–1)','Learned','Guided practice passed','Independent practice passed','Explain-back complete','Transfer self-check complete','Mastery assessment passed','Mastery achieved','Fresh assessment','Fresh recall','Next review (UTC)','Official source','Recorded attempts'
  ],rows.map(r=>[...r.slice(0,23),date(r[23]),r[24],r[25]]));
  topics.setColumnWidth(4,270).setColumnWidth(5,240).setColumnWidth(6,260).setColumnWidth(7,440).setColumnWidth(11,250).setColumnWidth(25,340);
  topics.getRange(2,4,rows.length,4).setWrap(true);
  const names=new Map(rows.map(r=>[r[0],r[3]]));
  const history=writeIcsoTab(book,'ICSO2 Assessment history',['Topic ID','Topic','Local attempt sequence','Study date (UTC)','Mode','Score','Out of','Fresh question set'],m.history.map(r=>[r[0],names.get(r[0]),...r.slice(1)]));history.setColumnWidth(2,280);
  const queue=rows.filter(r=>['Revision due','Needs remediation'].includes(status(r))).sort((a,b)=>(a[23]??0)-(b[23]??0)||a[0].localeCompare(b[0]));
  const revision=writeIcsoTab(book,'ICSO2 Revision queue',['Topic ID','Topic','Class','Section','Status','Due (UTC)','Suggested action'],queue.map(r=>[r[0],r[3],r[1],r[2],status(r),date(r[23]),status(r)==='Revision due'?'Complete delayed recall / spaced revision':'Relearn, practise and repeat the independent stages']));
  revision.setColumnWidth(2,285).setColumnWidth(7,390);
  const independent=m.history.filter(r=>r[3]==='assessment'),attempts=independent.reduce((s,r)=>s+r[5],0),correct=independent.reduce((s,r)=>s+r[4],0);
  const overview=writeIcsoTab(book,'ICSO2 Overview',['Metric','Value'],[
    ['Mapped syllabus topic groups',rows.length+' / 70'],['Topics with diagnostic recorded',rows.filter(r=>r[12]).length],['Topics learned',rows.filter(r=>r[14]).length],
    ['Guided practice passed',rows.filter(r=>r[15]).length],['Independent practice passed',rows.filter(r=>r[16]).length],
    ['Explain-back completed',rows.filter(r=>r[17]).length],['Transfer self-check completed',rows.filter(r=>r[18]).length],
    ['Mastery assessment passed',rows.filter(r=>r[19]).length],['Currently mastered',rows.filter(mastered).length],
    ['Mastered with fresh assessment and recall',rows.filter(fresh).length],['Revision due',rows.filter(r=>status(r)==='Revision due').length],
    ['Needs remediation',rows.filter(r=>status(r)==='Needs remediation').length],
    ['Mastery assessment accuracy',attempts?correct+' / '+attempts+' ('+Math.round(100*correct/attempts)+'%)':'No attempts'],
    ['Mastery rule','5-question assessment: at least 4/5; independent practice 2/2; explain-back and transfer self-check; delayed recall 3/3.'],
    ['Memory cards marked known',(m.memory||[]).reduce((s,r)=>s+r[6],0)],
    ['Memory cards marked for review',(m.memory||[]).reduce((s,r)=>s+r[7],0)],
    ['Matching rounds completed',(m.memory||[]).reduce((s,r)=>s+r[9],0)],
    ['Open MCQ review items',(m.mistakes||[]).filter(r=>r[10]==='Open').length],
    ['Correct guesses flagged',(m.analytics||[]).reduce((s,r)=>s+r[11],0)],
    ['High-confidence wrong answers',(m.analytics||[]).reduce((s,r)=>s+r[10],0)],
    ['Last mastery sync (IST)',icsoIstDateTime(Date.now())]
  ]);
  overview.setColumnWidth(1,350).setColumnWidth(2,520).setTabColor('#0F766E');overview.getRange(2,2,overview.getLastRow()-1,1).setWrap(true);
  const groups=[];
  for(const g of ['5','6'])for(const section of ['Logical reasoning','Computer science','AI, robotics & IT','Achievers']){
    const set=rows.filter(r=>r[1].split('/').includes(g)&&r[2]===section);if(set.length)groups.push([g,section,set.length,set.filter(r=>r[14]).length,set.filter(r=>r[19]).length,set.filter(mastered).length,set.filter(fresh).length,set.filter(r=>status(r)==='Revision due').length,set.filter(r=>r[11]==='Needs remediation').length]);
  }
  const sections=writeIcsoTab(book,'ICSO2 Section progress',['Class','Section','Mapped','Learned','Assessment passed','Currently mastered','Fresh mastery','Revision due','Needs remediation'],groups);sections.setColumnWidth(2,240);
  if(m.memory){const tab=writeIcsoTab(book,'ICSO2 Memory Progress',['Topic ID','Topic','Class','Section','Memory cards total','Cards seen','Cards marked known','Cards to revisit','Best match score','Matching rounds','Sequence completed','Last review (UTC)','Next review day'],m.memory);tab.setColumnWidth(2,250);}
  if(m.analytics){const tab=writeIcsoTab(book,'ICSO2 MCQ Analytics',['Topic ID','Topic','Attempt ID','Study date (UTC)','Mode','Score','Out of','Fresh questions','Confidence by question (0=guess,1=unsure,2=sure)','Correct while sure','Wrong while sure','Correct guesses','Options eliminated'],m.analytics);tab.setColumnWidth(2,250);tab.setColumnWidth(9,330);}
  if(m.mistakes){const tab=writeIcsoTab(book,'ICSO2 Mistake Notebook',['Topic ID','Topic','Question key','Question','Selected answer','Correct answer','Error type','Confidence','Study date (UTC)','Times repeated','Status'],m.mistakes);tab.setColumnWidth(2,230).setColumnWidth(4,450).setColumnWidth(5,250).setColumnWidth(6,250);}
}

// ICSO2 cloud protocol v2. One private pairing = one learner. Topic revisions are server-owned.
function icsoCloudRecord(r) {
  if(!r||typeof r!=='object'||Array.isArray(r))return false;
  const flags=['learned','diagnosticDone','practiceOK','independentOK','explainBackOK','transferOK','passed','mastered','failed','assessmentFresh','recallFresh'];
  const allowed=new Set(['seen','history','stage','due','confidence','diagnosticScore','memory','mistakes',...flags]);
  const int=(n,a,b)=>Number.isSafeInteger(n)&&n>=a&&n<=b;
  const date=s=>typeof s==='string'&&/^\d{4}-\d\d-\d\d$/.test(s);
  const totals={diagnostic:[1],practice:[1],independent:[2],assessment:[2,5],recall:[1,3],challenge:[3],elimination:[1]};
  const hasNewEvidence=['independentOK','explainBackOK','transferOK'].some(k=>Object.prototype.hasOwnProperty.call(r,k));
  const memory=r.memory===undefined||!!r.memory&&typeof r.memory==='object'&&!Array.isArray(r.memory)&&
    ['seen','known','missed'].every(k=>Array.isArray(r.memory[k])&&r.memory[k].length<=100&&r.memory[k].every(x=>typeof x==='string'&&x.length>0&&x.length<=120))&&
    new Set(r.memory.seen).size===r.memory.seen.length&&new Set(r.memory.known).size===r.memory.known.length&&new Set(r.memory.missed).size===r.memory.missed.length&&
    int(r.memory.matchBest??0,0,4)&&int(r.memory.matchRuns??0,0,100000)&&typeof (r.memory.sequenceDone??false)==='boolean'&&int(r.memory.sequenceBest??0,0,1)&&
    (r.memory.lastReview==null||date(r.memory.lastReview))&&(r.memory.nextReview==null||int(r.memory.nextReview,0,100000));
  const errorTypes=['unclassified','didnt_know','confused','misread','calculation','careless','overconfident','lucky_guess'];
  const mistakes=r.mistakes===undefined||Array.isArray(r.mistakes)&&r.mistakes.length<=100&&r.mistakes.every(m=>m&&typeof m==='object'&&!Array.isArray(m)&&
    Object.keys(m).every(k=>['questionKey','question','selected','correct','errorType','confidence','date','attempts','resolved','mode','reviewedAt'].includes(k))&&
    typeof m.questionKey==='string'&&m.questionKey.length>0&&m.questionKey.length<=180&&typeof m.question==='string'&&m.question.length<=1000&&
    typeof m.selected==='string'&&m.selected.length<=400&&typeof m.correct==='string'&&m.correct.length<=400&&errorTypes.includes(m.errorType)&&
    int(m.confidence,0,2)&&date(m.date)&&int(m.attempts,1,100000)&&typeof m.resolved==='boolean'&&
    ['diagnostic','practice','independent','assessment','recall','challenge','elimination'].includes(m.mode)&&
    (m.reviewedAt===undefined||date(m.reviewedAt)));
  return Object.keys(r).every(k=>allowed.has(k))&&flags.every(k=>r[k]===undefined||typeof r[k]==='boolean')&&
    (r.confidence===undefined||r.confidence===null||int(r.confidence,0,2))&&(r.diagnosticScore===undefined||r.diagnosticScore===null||int(r.diagnosticScore,0,1))&&
    Array.isArray(r.seen)&&r.seen.length<=100&&new Set(r.seen).size===r.seen.length&&r.seen.every(n=>int(n,0,100))&&
    int(r.stage,0,4)&&(r.due==null||int(r.due,0,100000))&&(!r.mastered||r.passed)&&(!r.passed||r.due!=null)&&
    (!hasNewEvidence||!r.mastered||(r.independentOK===true&&r.explainBackOK===true&&r.transferOK===true))&&
    (!hasNewEvidence||!r.passed||(r.practiceOK===true&&r.independentOK===true&&r.explainBackOK===true&&r.transferOK===true))&&memory&&mistakes&&
    Array.isArray(r.history)&&r.history.length<=60&&r.history.every(h=>h&&Object.keys(h).every(k=>['attemptId','mode','date','score','total','fresh','confidence','eliminated','correctSure','wrongSure','correctGuess','eliminationValid'].includes(k))&&
      (h.attemptId===undefined||typeof h.attemptId==='string'&&/^[a-f0-9-]{36}$/.test(h.attemptId))&&totals[h.mode]?.includes(h.total)&&typeof h.date==='string'&&/^\d{4}-\d\d-\d\d$/.test(h.date)&&int(h.score,0,h.total)&&typeof h.fresh==='boolean'&&
      (h.confidence===undefined||Array.isArray(h.confidence)&&h.confidence.length===h.total&&h.confidence.every(x=>int(x,0,2)))&&
      (h.eliminated===undefined||Array.isArray(h.eliminated)&&h.eliminated.length===h.total&&h.eliminated.every(x=>int(x,0,4)))&&
      ['correctSure','wrongSure','correctGuess'].every(k=>h[k]===undefined||int(h[k],0,h.total))&&
      (h.eliminationValid===undefined||typeof h.eliminationValid==='boolean'));
}

function icsoCloudEqual(a,b){return JSON.stringify(a??null)===JSON.stringify(b??null)}
function icsoCloudMerge(current,changes){
  const conflicts=[];let accepted=0;
  for(const change of changes){const {id,base,record}=change;const old=current[id]||{rev:0,record:null};
    if(icsoCloudEqual(old.record,record))continue; // idempotent retry
    if(old.rev!==base){conflicts.push(id);continue;}
    current[id]={rev:old.rev+1,record};accepted++;
  }
  return {current,conflicts,accepted};
}
function icsoCloudReport(metadata,current){
  const day=Math.floor(Date.now()/86400000),history=[],memory=[],analytics=[],mistakes=[];
  const hasMemoryMeta=Array.isArray(metadata.memory)&&metadata.memory.length===70;
  const memoryMeta=new Map((metadata.memory||[]).map(row=>[row[0],row]));
  const topics=metadata.topics.map(row=>{
    const raw=current[row[0]]?.record||{},h=raw.history||[];
    const legacyPassed=raw.passed&&!['independentOK','explainBackOK','transferOK'].every(k=>raw[k]===true);
    const r=legacyPassed?{...raw,passed:false,mastered:false,failed:false,due:null,stage:0,assessmentFresh:false,recallFresh:false}:raw;
    const state=r.failed?'Needs remediation':r.due!=null&&r.due<=day?'Revision due':r.mastered?'Mastered':r.passed?'Recall scheduled':r.learned?'Learning':'Not started';
    h.forEach((a,i)=>{
      history.push([row[0],i+1,a.date,a.mode,a.score,a.total,a.fresh]);
      analytics.push([row[0],row[3],a.attemptId||'',a.date,a.mode,a.score,a.total,!!a.fresh,(a.confidence||[]).join('/'),a.correctSure||0,a.wrongSure||0,a.correctGuess||0,(a.eliminated||[]).reduce((x,y)=>x+y,0)]);
    });
    const mem=r.memory||{},mm=memoryMeta.get(row[0])||[];
    if(hasMemoryMeta)memory.push([row[0],row[3],row[1],row[2],mm[4],(mem.seen||[]).length,(mem.known||[]).length,(mem.missed||[]).length,mem.matchBest||0,mem.matchRuns||0,!!mem.sequenceDone,mem.lastReview||'',mem.nextReview??null]);
    for(const m of r.mistakes||[])mistakes.push([row[0],row[3],m.questionKey,m.question,m.selected,m.correct,m.errorType||'unclassified',m.confidence??1,m.date,m.attempts||1,m.resolved?'Reviewed':'Open']);
    return [...row.slice(0,11),state,!!r.diagnosticDone,r.diagnosticScore??'',!!r.learned,!!r.practiceOK,!!r.independentOK,!!r.explainBackOK,!!r.transferOK,!!r.passed,!!r.mastered,!!r.assessmentFresh,!!r.recallFresh,r.due??null,row[24],h.length];
  });
  analytics.sort((a,b)=>String(b[3]).localeCompare(String(a[3])));mistakes.sort((a,b)=>String(b[8]).localeCompare(String(a[8])));
  const report={version:1,day,topics,history,analytics:analytics.slice(0,1000),mistakes:mistakes.slice(0,500)};if(hasMemoryMeta)report.memory=memory;return report;
}

function syncIcsoCloud(book,request,properties){
  const cloud=request.cloud, meta=request.summary?.mastery;
  const device=cloud?.device;
  if(!cloud||cloud.version!==2||typeof device!=='string'||!/^[a-f0-9-]{36}$/.test(device)||typeof cloud.legacy!=='boolean'||!Array.isArray(cloud.changes)||cloud.changes.length>70||validateIcso2Mastery(meta))throw new Error('Invalid cloud payload');
  const ids=new Set();for(const c of cloud.changes){if(!c||!/^T0(?:0[1-9]|[1-6][0-9]|70)$/.test(c.id)||ids.has(c.id)||!Number.isSafeInteger(c.base)||c.base<0||!icsoCloudRecord(c.record))throw new Error('Invalid topic change');ids.add(c.id);}
  let tab=book.getSheetByName('_ICSO2 cloud state'); const current={};
  if(tab&&tab.getLastRow()>1){for(const [id,rev,json] of tab.getRange(2,1,tab.getLastRow()-1,3).getValues()){const record=JSON.parse(json);if(!/^T0(?:0[1-9]|[1-6][0-9]|70)$/.test(id)||!Number.isSafeInteger(rev)||rev<1||!icsoCloudRecord(record))throw new Error('Stored cloud state needs owner review');current[id]={rev,record};}}
  // An upgraded browser must not silently wipe an earlier one-way report. Preserve its history as a static migration archive.
  if(!tab){const prior=book.getSheetByName('ICSO2 Topic mastery');if(prior&&prior.getLastRow()>1){const rows=prior.getRange(2,1,prior.getLastRow()-1,20).getValues();const active=rows.filter(r=>r[11]===true||Number(r[19])>0);if(active.length&&(!cloud.legacy||!active.every(r=>ids.has(r[0]))))return {migrationRequired:true};}if(prior&&!book.getSheetByName('ICSO2 Pre-cloud mastery'))prior.copyTo(book).setName('ICSO2 Pre-cloud mastery');const hist=book.getSheetByName('ICSO2 Assessment history');if(hist&&!book.getSheetByName('ICSO2 Pre-cloud history'))hist.copyTo(book).setName('ICSO2 Pre-cloud history');tab=book.insertSheet('_ICSO2 cloud state');tab.getRange(1,1,1,3).setValues([['Topic ID','Revision','Record JSON']]);tab.hideSheet();}
  const result=icsoCloudMerge(current,cloud.changes);const entries=Object.entries(current).sort(([a],[b])=>a.localeCompare(b));
  if(entries.length){tab.getRange(2,1,entries.length,3).setValues(entries.map(([id,v])=>[id,v.rev,JSON.stringify(v.record)]));}
  const canonical=icsoCloudReport(meta,current);const issue=validateIcso2Mastery(canonical);if(issue)throw new Error('Invalid canonical report: '+JSON.stringify(issue));
  const fingerprint=Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(canonical)));
  if(properties.getProperty('ICSO2_REPORT_HASH')!==fingerprint){writeIcso2Mastery(book,canonical);SpreadsheetApp.flush();properties.setProperty('ICSO2_REPORT_HASH',fingerprint);}
  const analyticsAck=syncIcsoAnalytics(book,cloud.analytics||null);
  let owner=properties.getProperty('ICSO2_LEGACY_DEVICE');if(cloud.legacy&&!owner){properties.setProperty('ICSO2_LEGACY_DEVICE',device);owner=device;}
  return {protocol:2,records:current,conflicts:result.conflicts,accepted:result.accepted,legacyAllowed:cloud.legacy&&owner===device,masterySaved:true,analyticsAck,receiverVersion:'2026.12.12.1'};
}
// Run manually as spreadsheet owner only when moving legacy reporting to a different device.
function resetIcsoLegacyDevice(){const p=PropertiesService.getScriptProperties();p.deleteProperty('ICSO2_LEGACY_DEVICE');p.deleteProperty('ICSO2_LEGACY_HASH');}


// ICSO parent analytics v1 — append-only question/session evidence; all displayed timestamps are IST.
function icsoIstDateTime(value) {
  const ms = typeof value === 'number' ? value : Date.parse(value);
  return Number.isFinite(ms) ? Utilities.formatDate(new Date(ms), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss') : '';
}
function icsoIstDate(value) {
  const ms = typeof value === 'number' ? value : Date.parse(value);
  return Number.isFinite(ms) ? Utilities.formatDate(new Date(ms), 'Asia/Kolkata', 'yyyy-MM-dd') : '';
}
function icsoAnalyticsValid(batch) {
  if (batch == null) return {sessions: [], attempts: []};
  const bad = rule => { throw new Error('Invalid analytics payload: ' + rule); };
  const uuid = x => typeof x === 'string' && /^[a-f0-9-]{36}$/.test(x);
  const int = (x, min, max) => Number.isSafeInteger(x) && x >= min && x <= max;
  const text = (x, max, min=0) => typeof x === 'string' && x.length >= min && x.length <= max;
  const now = Date.now();
  if (!batch || batch.version !== 1 || !Array.isArray(batch.sessions) || batch.sessions.length > 12 ||
      !Array.isArray(batch.attempts) || batch.attempts.length > 35) return bad('batch_shape');
  const sessions = new Set();
  for (const [i, s] of batch.sessions.entries()) {
    if (!s || !uuid(s.id) || sessions.has(s.id) || !int(s.startedAt, 946684800000, now + 300000) ||
        !int(s.endedAt, s.startedAt, now + 300000) || !int(s.elapsedMs, 0, 604800000) ||
        !int(s.activeMs, 0, s.elapsedMs + 15000) || !['learning','recall','exam'].includes(s.kind) ||
        !Array.isArray(s.topics) || s.topics.length > 20 || !s.topics.every(x => text(x,80)) ||
        !int(s.questionsAttempted,0,10000) || !int(s.correctAnswers,0,s.questionsAttempted) ||
        !text(s.endReason || '',40)) return bad('session_row_' + (i + 1));
    sessions.add(s.id);
  }
  const attempts = new Set();
  const allowedModes = new Set(['daily','review','mixed','diagnostic','practice','independent','assessment','recall','challenge','elimination','exam_drill','reserved_mock','coach']);
  const allowedPhases = new Set(['practice','check','review','mixed','exam','diagnostic','independent','assessment','recall','challenge','elimination']);
  for (const [i, a] of batch.attempts.entries()) {
    if (!a || !uuid(a.id) || attempts.has(a.id) || !int(a.timestampMs,946684800000,now+300000) ||
        !(a.sessionId == null || uuid(a.sessionId)) || !text(a.topicId,80,1) || !text(a.topic || '',160) ||
        !allowedModes.has(a.mode) || !allowedPhases.has(a.phase) || !text(a.questionId,180,1) ||
        !['fresh','repeated','unknown'].includes(a.questionType) || !['recall_then_mcq','mcq_only'].includes(a.answerMode) ||
        typeof a.recallAttempted !== 'boolean' || !(a.recallCorrect === null || typeof a.recallCorrect === 'boolean') ||
        typeof a.answered !== 'boolean' || typeof a.correct !== 'boolean' ||
        !(a.answerIndex === null || int(a.answerIndex,0,3)) || !(a.confidence === null || int(a.confidence,0,2)) ||
        !(a.responseMs === null || int(a.responseMs,0,600000)) || !int(a.hintsUsed,0,10) ||
        !(a.retentionDays === null || int(a.retentionDays,0,100000)) || !text(a.source,40,1)) return bad('attempt_row_' + (i + 1));
    if (a.correct && !a.answered) return bad('correct_without_answer_' + (i + 1));
    if (a.recallCorrect === true && !a.recallAttempted) return bad('recall_correct_without_attempt_' + (i + 1));
    attempts.add(a.id);
  }
  return batch;
}
function icsoEnsureAppendTab(book, name, headers) {
  const tab = book.getSheetByName(name) || book.insertSheet(name);
  if (tab.getLastRow() === 0) {
    tab.getRange(1,1,1,headers.length).setValues([headers]);
    tab.setHiddenGridlines(true).setFrozenRows(1).setRowHeight(1,42);
    tab.getRange(1,1,1,headers.length).setBackground('#17324D').setFontColor('#FFFFFF')
      .setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');
  } else {
    const actual = tab.getRange(1,1,1,headers.length).getDisplayValues()[0];
    if (actual[0] !== headers[0]) throw new Error('Analytics sheet header mismatch: ' + name);
  }
  return tab;
}
function icsoAppendUnique(book, name, headers, items, mapRow) {
  const tab = icsoEnsureAppendTab(book, name, headers);
  const last = tab.getLastRow();
  const existing = new Set(last > 1 ? tab.getRange(2,1,last-1,1).getDisplayValues().flat() : []);
  const fresh = items.filter(x => !existing.has(x.id));
  if (fresh.length) {
    const start = last + 1;
    if (tab.getMaxRows() < start + fresh.length - 1) tab.insertRowsAfter(tab.getMaxRows(), start + fresh.length - 1 - tab.getMaxRows());
    const values = fresh.map(mapRow);
    tab.getRange(start,1,values.length,headers.length).setValues(values);
    tab.getRange(start,1,values.length,headers.length).setFontColor('#17324D').setVerticalAlignment('middle');
  }
  return items.map(x => x.id); // Existing IDs are acknowledged too: retries are idempotent.
}
function icsoPct(correct, total) {
  return total ? Math.round(100 * correct / total) + '% (' + correct + '/' + total + ')' : 'Pending';
}
function icsoRetentionCell(rows, target, tolerance, field) {
  const set = rows.filter(r => Number.isInteger(r.retentionDays) && Math.abs(r.retentionDays - target) <= tolerance);
  if (!set.length) return 'Pending';
  if (field === 'recall') {
    const attempted = set.filter(r => r.recallAttempted);
    return attempted.length ? icsoPct(attempted.filter(r => r.recallCorrect === true).length, attempted.length) : 'No recall entry';
  }
  const answered = set.filter(r => r.answered);
  return answered.length ? icsoPct(answered.filter(r => r.correct).length, answered.length) : 'No MCQ answer';
}
function icsoWriteAnalyticsViews(book) {
  const sessionsTab = book.getSheetByName('Study sessions');
  const attemptsTab = book.getSheetByName('MCQ attempt history');
  const sessionRows = sessionsTab && sessionsTab.getLastRow() > 1 ? sessionsTab.getRange(2,1,sessionsTab.getLastRow()-1,11).getValues() : [];
  const attemptRows = attemptsTab && attemptsTab.getLastRow() > 1 ? attemptsTab.getRange(2,1,attemptsTab.getLastRow()-1,20).getValues() : [];

  // Last 30 local calendar dates, based on Asia/Kolkata rather than UTC day boundaries.
  const days = [];
  for (let i=29;i>=0;i--) days.push(icsoIstDate(Date.now() - i*86400000));
  const daily = new Map(days.map(d => [d,{sessions:0,active:0,elapsed:0,mcq:0,right:0,recall:0,recallRight:0,topics:new Set()}]));
  for (const r of sessionRows) {
    const d = String(r[1] || ''), x = daily.get(d); if (!x) continue;
    x.sessions++; x.elapsed += Number(r[4]) || 0; x.active += Number(r[5]) || 0;
    String(r[7] || '').split(',').map(v => v.trim()).filter(Boolean).forEach(v => x.topics.add(v));
  }
  for (const r of attemptRows) {
    const d = String(r[1] || ''), x = daily.get(d); if (!x) continue;
    if (r[13] === true) { x.mcq++; if (r[14] === true) x.right++; }
    if (r[11] === true) { x.recall++; if (r[12] === true) x.recallRight++; }
  }
  const activity = days.map(d => {const x=daily.get(d);return [d,x.sessions,x.active,x.elapsed,x.mcq,x.right,x.recall,x.recallRight,x.topics.size];});
  const activityTab = writeIcsoTab(book,'Study activity (IST)',
    ['Study date (IST)','Completed sessions','Active minutes','Elapsed minutes','MCQ attempts','MCQ correct','Pre-option recall attempts','Exact recall correct','Distinct topic groups'],activity);
  activityTab.setColumnWidth(1,145).setColumnWidths(2,8,145);

  // Hour-of-day distribution uses the local start timestamp saved in the session tab.
  const hours = Array.from({length:24},(_,h)=>({hour:h,sessions:0,active:0,questions:0}));
  for (const r of sessionRows) {
    const stamp = String(r[2] || ''), h = Number(stamp.slice(11,13));
    if (!Number.isInteger(h) || h<0 || h>23) continue;
    hours[h].sessions++; hours[h].active += Number(r[5]) || 0; hours[h].questions += Number(r[8]) || 0;
  }
  const hourRows = hours.map(x => [String(x.hour).padStart(2,'0')+':00–'+String((x.hour+1)%24).padStart(2,'0')+':00',x.sessions,x.active,x.questions]);
  const hourTab = writeIcsoTab(book,'Study time distribution (IST)',
    ['Session start hour (IST)','Sessions','Active minutes','Questions attempted'],hourRows);
  hourTab.setColumnWidth(1,190);

  // Topic-level first-exposure, recall and retention checkpoints.
  const byTopic = new Map();
  const parsed = attemptRows.map(r => ({
    id:String(r[4]||''),topic:String(r[5]||r[4]||''),mode:String(r[6]||''),phase:String(r[7]||''),
    type:String(r[9]||''),recallAttempted:r[11]===true,recallCorrect:r[12]===true,
    answered:r[13]===true,correct:r[14]===true,confidence:r[15]===''?null:Number(r[15]),
    retentionDays:r[18]===''?null:Number(r[18]),date:String(r[2]||''),source:String(r[19]||'')
  }));
  for (const x of parsed) { if (!x.id) continue; if (!byTopic.has(x.id)) byTopic.set(x.id,[]); byTopic.get(x.id).push(x); }
  const retentionRows = [...byTopic.entries()].sort(([a],[b])=>a.localeCompare(b)).map(([id,rows]) => {
    const fresh = rows.filter(x=>x.phase==='check'&&x.type==='fresh'&&x.answered);
    const recalls = rows.filter(x=>x.recallAttempted);
    const delayed = rows.filter(x=>x.phase==='review'&&x.type==='fresh'&&x.answered);
    const last = rows.map(x=>x.date).filter(Boolean).sort().at(-1) || '';
    return [id,rows[0].topic,icsoPct(fresh.filter(x=>x.correct).length,fresh.length),fresh.length,
      icsoPct(recalls.filter(x=>x.recallCorrect).length,recalls.length),recalls.length,
      icsoRetentionCell(delayed,1,1,'recall'),icsoRetentionCell(delayed,1,1,'mcq'),
      icsoRetentionCell(delayed,7,2,'recall'),icsoRetentionCell(delayed,7,2,'mcq'),
      icsoRetentionCell(delayed,30,5,'recall'),icsoRetentionCell(delayed,30,5,'mcq'),last,rows.length];
  });
  const retentionTab = writeIcsoTab(book,'Recall & retention',
    ['Topic ID','Topic','Fresh check MCQ accuracy','Fresh check attempts','Exact pre-option recall accuracy','Recall attempts',
      'Day 1 exact recall','Day 1 MCQ accuracy','Day 7 exact recall','Day 7 MCQ accuracy','Day 30 exact recall','Day 30 MCQ accuracy','Latest attempt (IST)','Recorded attempts'],retentionRows);
  retentionTab.setColumnWidth(2,260).setColumnWidths(3,10,175);

  const freshChecks = parsed.filter(x=>x.phase==='check'&&x.type==='fresh'&&x.answered);
  const recallAttempts = parsed.filter(x=>x.recallAttempted);
  const delayed = parsed.filter(x=>x.phase==='review'&&x.type==='fresh'&&x.answered);
  const correctGuesses = parsed.filter(x=>x.answered&&x.correct&&x.confidence===0).length;
  const wrongSure = parsed.filter(x=>x.answered&&!x.correct&&x.confidence===2).length;
  const sessionCount = sessionRows.length;
  const activeMinutes = sessionRows.reduce((n,r)=>n+(Number(r[5])||0),0);
  const last7 = new Set(days.slice(-7));
  const activeDays = new Set(sessionRows.map(r=>String(r[1]||'')).filter(d=>last7.has(d))).size;
  const hourCounts = Array(24).fill(0);
  for (const r of sessionRows) {const h=Number(String(r[2]||'').slice(11,13));if(Number.isInteger(h)&&h>=0&&h<24)hourCounts[h]++;}
  const maxHour = Math.max(0,...hourCounts), peakHour = maxHour ? String(hourCounts.indexOf(maxHour)).padStart(2,'0')+':00' : 'Not enough data';
  const metrics = [
    ['Reporting timezone','Asia/Kolkata (IST)'],['Recorded MCQ attempts',parsed.length],['Fresh first-exposure check accuracy',icsoPct(freshChecks.filter(x=>x.correct).length,freshChecks.length)],
    ['Secure fresh check accuracy',icsoPct(freshChecks.filter(x=>x.correct&&[1,2].includes(x.confidence)).length,freshChecks.length)],
    ['Exact pre-option recall accuracy',icsoPct(recallAttempts.filter(x=>x.recallCorrect).length,recallAttempts.length)],
    ['Delayed fresh MCQ accuracy',icsoPct(delayed.filter(x=>x.correct).length,delayed.length)],
    ['Correct guesses',correctGuesses],['Wrong while sure',wrongSure],['Completed study sessions',sessionCount],
    ['Active study minutes',activeMinutes],['Active study days (last 7)',activeDays+' / 7'],['Most frequent session start hour (IST)',peakHour],
    ['Last analytics refresh (IST)',icsoIstDateTime(Date.now())]
  ];
  const learningTab = writeIcsoTab(book,'Learning effectiveness',['Parent metric','Value'],metrics);
  learningTab.setColumnWidth(1,340).setColumnWidth(2,380);
  learningTab.getRange(2,2,metrics.length,1).setWrap(true);
}
function syncIcsoAnalytics(book, rawBatch) {
  const batch = icsoAnalyticsValid(rawBatch);
  if (!batch.sessions.length && !batch.attempts.length) return {sessions:[],attempts:[]};
  const sessionAck = icsoAppendUnique(book,'Study sessions',
    ['Session ID','Study date (IST)','Started at (IST)','Ended at (IST)','Elapsed minutes','Active minutes','Activity type','Topic IDs','Questions attempted','Correct answers','End reason'],
    batch.sessions,s => [s.id,icsoIstDate(s.startedAt),icsoIstDateTime(s.startedAt),icsoIstDateTime(s.endedAt),
      Math.round(s.elapsedMs/60000*10)/10,Math.round(s.activeMs/60000*10)/10,s.kind,s.topics.join(', '),
      s.questionsAttempted,s.correctAnswers,s.endReason] );
  const attemptAck = icsoAppendUnique(book,'MCQ attempt history',
    ['Event ID','Study date (IST)','Attempted at (IST)','Session ID','Topic ID','Topic','Mode','Phase','Question ID','Question type',
      'Answer mode','Recall attempted','Exact recall correct','MCQ answered','MCQ correct','Confidence','Response seconds','Hints used','Retention day','Source'],
    batch.attempts,a => [a.id,icsoIstDate(a.timestampMs),icsoIstDateTime(a.timestampMs),a.sessionId||'',a.topicId,a.topic,a.mode,a.phase,
      a.questionId,a.questionType,a.answerMode,a.recallAttempted,a.recallCorrect===null?'':a.recallCorrect,a.answered,a.correct,
      a.confidence===null?'':a.confidence,a.responseMs===null?'':Math.round(a.responseMs/100)/10,a.hintsUsed,
      a.retentionDays===null?'':a.retentionDays,a.source]);
  icsoWriteAnalyticsViews(book);
  return {sessions:sessionAck,attempts:attemptAck};
}
