/**
 * Weekly digest (#38): one Sunday planning email that replaces the daily email.
 *
 * runWeeklyDigest() sends one email with:
 *   1. stories Done in the last 7 days, grouped by key result,
 *   2. each Goals key result's value against its target and the % expected by today (behind-pace ones flagged),
 *   3. open stories not in an open or future sprint, as suggestions for next week's sprint,
 *   4. links to the Jira project and Goals,
 * plus any Goals sync warnings (from a dry run of syncGoals, so nothing is written).
 *
 * Trigger: a weekly time-driven trigger on runWeeklyDigest, Sundays 5-6pm (see README).
 * previewWeeklyDigest() logs the plain-text email without sending it.
 * Links are built from Script Properties (ATLASSIAN_SITE, JIRA_PROJECT_KEY); no site or IDs in code.
 * All Jira and Goals text goes through escapeHtml (email.js) before it is put in HTML.
 * Helpers ending in "_" are pure and covered by tests/weekly-digest.test.js.
 */

const WD_MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

// ---------- Pure helpers ----------

/** Stories that moved to Done in the last 7 days. Same Done test as goals-sync (statusCategoryChangedDate). */
function wdDoneJql_(projectKey) {
  return 'project = "' + projectKey + '" AND issuetype = Story AND statusCategory = Done' +
    ' AND statusCategoryChangedDate >= -7d ORDER BY statusCategoryChangedDate DESC';
}

/** Open stories that are not in an open or future sprint (never planned, or left in a closed sprint). */
function wdBacklogJql_(projectKey) {
  return 'project = "' + projectKey + '" AND issuetype = Story AND statusCategory != Done' +
    ' AND (sprint is EMPTY OR sprint not in (openSprints(), futureSprints())) ORDER BY rank ASC';
}

/** month is 1-12. */
function wdDaysInMonth_(year, month) {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

/** Builds Jira and Goals links from the site and project key. site has no scheme ("x.atlassian.net"). */
function wdBuildLinks_(site, projectKey) {
  if (!site) return { jira: '', goals: '', issueBase: '' };
  const base = 'https://' + site;
  return {
    jira: base + '/browse/' + encodeURIComponent(projectKey),
    goals: base + '/goals',
    issueBase: base + '/browse/',
  };
}

/** "Dec 26 · Tell 12 people ..." -> "Tell 12 people ..." */
function wdStripMonthPrefix_(name) {
  return String(name || '').replace(/^[A-Z][a-z]{2} \d{2} · /, '');
}

function wdNumber_(value) {
  if (value === null || value === undefined || value === '') return null;
  const n = Number(value);
  return isFinite(n) ? n : null;
}

/**
 * Pace of one metric.
 * progressPct = (current - start) / (target - start); expectedPct = dayOfMonth / daysInMonth. Both 0-100, rounded.
 * A missing current value counts as the start value (hasValue false). Behind = progress below expected.
 */
function wdPace_(metric, dayOfMonth, daysInMonth) {
  const start = wdNumber_(metric.startValue) || 0;
  const target = wdNumber_(metric.targetValue);
  const rawCurrent = wdNumber_(metric.currentValue);
  const current = rawCurrent === null ? start : rawCurrent;
  const expected = Math.min(1, Math.max(0, dayOfMonth / daysInMonth));
  let progress;
  if (target === null) progress = null;
  else if (target === start) progress = current >= target ? 1 : 0;
  else progress = Math.max(0, (current - start) / (target - start));
  return {
    current: current,
    target: target,
    hasValue: rawCurrent !== null,
    progressPct: progress === null ? null : Math.round(progress * 100),
    expectedPct: Math.round(expected * 100),
    behind: progress !== null && progress < 1 && progress < expected,
  };
}

/** One row per metric of this month's key results, behind-pace rows first (otherwise in Goals order). */
function wdBuildKrRows_(keyResults, dayOfMonth, daysInMonth) {
  const rows = [];
  (keyResults || []).forEach((kr) => {
    (kr.metricTargets || []).forEach((m) => {
      rows.push(Object.assign({ krName: wdStripMonthPrefix_(kr.name), metricName: m.metricName || '' },
        wdPace_(m, dayOfMonth, daysInMonth)));
    });
  });
  return rows
    .map((r, i) => ({ r: r, i: i }))
    .sort((a, b) => (Number(b.r.behind) - Number(a.r.behind)) || (a.i - b.i))
    .map((x) => x.r);
}

/** {epicKey: KR display name}, from the "Jira epic: KEY-1" line in each KR description (gsParseEpicKey_ in goals-sync.js). */
function wdEpicToKr_(keyResults) {
  const map = {};
  (keyResults || []).forEach((kr) => {
    const epic = gsParseEpicKey_(kr.description);
    if (epic) map[epic] = wdStripMonthPrefix_(kr.name);
  });
  return map;
}

/** Jira issue -> {key, summary, epicKey}. */
function wdMapIssue_(issue) {
  const f = (issue && issue.fields) || {};
  return {
    key: String((issue && issue.key) || ''),
    summary: String(f.summary || '(no summary)'),
    epicKey: f.parent && f.parent.key ? String(f.parent.key) : null,
  };
}

/**
 * Groups issues by the key result of their epic. Issues whose epic matches no key result go to "Other", last.
 * Returns [{group, stories:[{key, summary, epicKey}]}].
 */
function wdGroupByKr_(issues, keyResults) {
  const epicToKr = wdEpicToKr_(keyResults);
  const groups = {};
  const order = [];
  (issues || []).map(wdMapIssue_).forEach((s) => {
    const name = (s.epicKey && epicToKr[s.epicKey]) || 'Other';
    if (!groups[name]) { groups[name] = []; order.push(name); }
    groups[name].push(s);
  });
  const sorted = order.filter((n) => n !== 'Other').concat(order.indexOf('Other') === -1 ? [] : ['Other']);
  return sorted.map((n) => ({ group: n, stories: groups[n] }));
}

function wdCount_(groups) {
  return (groups || []).reduce((t, g) => t + g.stories.length, 0);
}

function wdPctLabel_(row) {
  return row.progressPct === null ? 'no target' : row.progressPct + '%';
}

function wdValueLabel_(row) {
  const v = row.current + ' / ' + (row.target === null ? '?' : row.target);
  return row.hasValue ? v : v + ' (no value yet)';
}

/**
 * Builds the email from already-fetched data. Any of done/krRows/backlog may be null (= could not be read).
 * data: {dateLabel, done:[group], krRows:[row], expectedPct, backlog:[group], warnings:[string], links:{jira, goals, issueBase}}
 * Returns {subject, plain, html}.
 */
function wdBuildDigest_(data) {
  return {
    subject: 'Weekly Career Plan: ' + data.dateLabel,
    plain: wdRenderPlain_(data),
    html: wdRenderHtml_(data),
  };
}

function wdRenderPlain_(data) {
  const out = [];
  const links = data.links || {};
  out.push('Last week in review, and what to plan for next week.', '');

  if (data.done === null) {
    out.push('DONE THIS WEEK', '  Could not read Jira (see the execution log).');
  } else {
    out.push('DONE THIS WEEK (' + wdCount_(data.done) + ')');
    if (!data.done.length) out.push('  Nothing moved to Done in the last 7 days.');
    data.done.forEach((g) => {
      out.push('  ' + g.group);
      g.stories.forEach((s) => out.push('    - ' + s.key + ' ' + s.summary));
    });
  }
  out.push('');

  if (data.krRows === null) {
    out.push('KEY RESULTS', '  Could not read Goals (see the execution log).');
  } else {
    const behind = data.krRows.filter((r) => r.behind).length;
    out.push('KEY RESULTS (' + data.expectedPct + '% of the month gone; ' + behind + ' behind pace)');
    if (!data.krRows.length) out.push('  No key results for this month yet.');
    data.krRows.forEach((r) => {
      out.push('  ' + (r.behind ? '[BEHIND] ' : '') + r.krName + ': ' + wdValueLabel_(r) + ' = ' + wdPctLabel_(r) +
        ', expected ' + r.expectedPct + '%');
    });
  }
  out.push('');

  if (data.backlog === null) {
    out.push('SUGGESTED FOR NEXT SPRINT', '  Could not read Jira (see the execution log).');
  } else {
    out.push('SUGGESTED FOR NEXT SPRINT (' + wdCount_(data.backlog) + ' open stories not in a sprint)');
    if (!data.backlog.length) out.push('  None: every open story is already in a sprint. Add stories under the behind-pace key results.');
    data.backlog.forEach((g) => {
      out.push('  ' + g.group);
      g.stories.forEach((s) => out.push('    - ' + s.key + ' ' + s.summary));
    });
  }
  out.push('');

  if (data.warnings && data.warnings.length) {
    out.push('SYNC WARNINGS (' + data.warnings.length + ')');
    data.warnings.forEach((w) => out.push('  - ' + w));
    out.push('');
  }

  out.push('LINKS');
  out.push('  Jira: ' + (links.jira || 'not set (ATLASSIAN_SITE)'));
  out.push('  Goals: ' + (links.goals || 'not set (ATLASSIAN_SITE)'));
  return out.join('\n');
}

function wdEsc_(value) {
  return escapeHtml(String(value === null || value === undefined ? '' : value));
}

function wdHtmlStories_(groups, issueBase, emptyText) {
  if (!groups.length) return '<p style="font-size: 13px; color: #5D6D7E; margin: 0;">' + wdEsc_(emptyText) + '</p>';
  return groups.map((g) => {
    const items = g.stories.map((s) => {
      const key = issueBase
        ? '<a href="' + wdEsc_(issueBase + s.key) + '" style="color: #2D7DD2; text-decoration: none;">' + wdEsc_(s.key) + '</a>'
        : wdEsc_(s.key);
      return '<li style="margin-bottom: 4px;">' + key + ' ' + wdEsc_(s.summary) + '</li>';
    }).join('');
    return '<div style="font-size: 13px; font-weight: 700; color: #1A2744; margin: 10px 0 4px;">' + wdEsc_(g.group) + '</div>' +
      '<ul style="font-size: 13px; color: #1A2744; margin: 0; padding-left: 20px;">' + items + '</ul>';
  }).join('');
}

function wdHtmlUnreadable_(what) {
  return '<p style="font-size: 13px; color: #B03A2E; margin: 0;">Could not read ' + wdEsc_(what) + ' (see the execution log).</p>';
}

function wdRenderHtml_(data) {
  const links = data.links || {};
  const card = 'background-color: #ffffff; border-radius: 8px; padding: 20px 24px; margin-bottom: 16px; border: 1px solid #e2e8ef;';
  const label = 'font-size: 10px; font-weight: 700; text-transform: uppercase; letter-spacing: 1.5px; color: #8695A3; margin-bottom: 14px;';
  const section = (title, body) => '<div style="' + card + '"><div style="' + label + '">' + wdEsc_(title) + '</div>' + body + '</div>';

  const done = data.done === null
    ? section('Done this week', wdHtmlUnreadable_('Jira'))
    : section('Done this week (' + wdCount_(data.done) + ')',
      wdHtmlStories_(data.done, links.issueBase, 'Nothing moved to Done in the last 7 days.'));

  let krs;
  if (data.krRows === null) {
    krs = section('Key results', wdHtmlUnreadable_('Goals'));
  } else {
    const rows = data.krRows.map((r) => {
      const color = r.behind ? '#B03A2E' : '#1E8449';
      return '<tr>' +
        '<td style="padding: 4px 8px 4px 0; font-size: 13px; color: #1A2744;">' + (r.behind ? '&#9888; ' : '') + wdEsc_(r.krName) + '</td>' +
        '<td style="padding: 4px 8px; font-size: 13px; color: #1A2744; white-space: nowrap;">' + wdEsc_(wdValueLabel_(r)) + '</td>' +
        '<td style="padding: 4px 0 4px 8px; font-size: 13px; font-weight: 700; color: ' + color + '; white-space: nowrap;">' +
        wdEsc_(wdPctLabel_(r)) + '</td></tr>';
    }).join('');
    const behind = data.krRows.filter((r) => r.behind).length;
    const intro = '<p style="font-size: 13px; color: #5D6D7E; margin: 0 0 8px;">' +
      wdEsc_(data.expectedPct + '% of the month is gone; ' + behind + ' key result(s) behind pace.') + '</p>';
    krs = section('Key results', data.krRows.length
      ? intro + '<table style="border-collapse: collapse; width: 100%;">' + rows + '</table>'
      : '<p style="font-size: 13px; color: #5D6D7E; margin: 0;">No key results for this month yet.</p>');
  }

  const backlog = data.backlog === null
    ? section('Suggested for next sprint', wdHtmlUnreadable_('Jira'))
    : section('Suggested for next sprint (' + wdCount_(data.backlog) + ')',
      wdHtmlStories_(data.backlog, links.issueBase,
        'None: every open story is already in a sprint. Add stories under the behind-pace key results.'));

  const warnings = data.warnings && data.warnings.length
    ? section('Sync warnings (' + data.warnings.length + ')',
      '<ul style="font-size: 13px; color: #B03A2E; margin: 0; padding-left: 20px;">' +
      data.warnings.map((w) => '<li style="margin-bottom: 4px;">' + wdEsc_(w) + '</li>').join('') + '</ul>')
    : '';

  const link = (href, text) => href
    ? '<a href="' + wdEsc_(href) + '" style="color: #ffffff; font-size: 13px; text-decoration: none; margin: 0 10px;">' + wdEsc_(text) + ' &rarr;</a>'
    : '';

  return [
    '<div style="font-family: &quot;Helvetica Neue&quot;, Arial, sans-serif; max-width: 600px; margin: 0 auto; background-color: #f5f7fa;">',
    '<div style="background-color: #1E3A5F; padding: 28px 32px 20px;">',
    '<div style="color: rgba(255,255,255,0.55); font-size: 10px; font-weight: 700; text-transform: uppercase; letter-spacing: 2px; margin-bottom: 8px;">Weekly Career Plan</div>',
    '<div style="color: rgba(255,255,255,0.65); font-size: 14px;">' + wdEsc_(data.dateLabel) + '</div>',
    '</div>',
    '<div style="padding: 20px 24px;">',
    done, krs, backlog, warnings,
    '</div>',
    '<div style="background-color: #1E3A5F; padding: 14px 32px; text-align: center;">',
    link(links.jira, 'Jira board'), link(links.goals, 'Goals'),
    '</div>',
    '</div>',
  ].join('\n');
}

// ---------- GAS-bound functions ----------

/** Reads Sheet2 B2:C10 (same config as runDailyCoach). Returns {} if the tab is missing. */
function wdReadSheetConfig_() {
  const config = {};
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet2');
  if (sheet) sheet.getRange('B2:C10').getValues().forEach((r) => { config[r[0]] = r[1]; });
  return config;
}

/** Fetches everything and builds the digest. Returns {recipient, subject, plain, html}, or null if Atlassian is not set up. */
function wdCollect_() {
  const atl = atlGetConfig_();
  if (!atl) return null;
  const now = new Date();
  const tz = Session.getScriptTimeZone();
  const sheetConfig = wdReadSheetConfig_();

  // Dry run of the Goals sync, only to collect its warnings. It writes nothing.
  let okrSheet = null;
  try {
    okrSheet = sheetConfig.OKR_SHEET_ID ? getCurrentOKRSheet(sheetConfig) : null;
  } catch (e) {
    Logger.log('Weekly digest: could not open the OKR sheet: ' + (e && e.message ? e.message : e));
  }
  syncGoals(okrSheet, { forceDryRun: true });
  const warnings = getGoalsSyncWarnings();

  const keyResults = getMonthKeyResults(now);
  const doneIssues = jiraSearch(wdDoneJql_(atl.projectKey), ['summary', 'parent']);
  const backlogIssues = jiraSearch(wdBacklogJql_(atl.projectKey), ['summary', 'parent']);

  const day = Number(Utilities.formatDate(now, tz, 'd'));
  const year = Number(Utilities.formatDate(now, tz, 'yyyy'));
  const month = Number(Utilities.formatDate(now, tz, 'M'));
  const daysInMonth = wdDaysInMonth_(year, month);

  const digest = wdBuildDigest_({
    dateLabel: WD_MONTH_NAMES[month - 1] + ' ' + day + ', ' + year,
    done: doneIssues === null ? null : wdGroupByKr_(doneIssues, keyResults || []),
    krRows: keyResults === null ? null : wdBuildKrRows_(keyResults, day, daysInMonth),
    expectedPct: Math.round(Math.min(1, day / daysInMonth) * 100),
    backlog: backlogIssues === null ? null : wdGroupByKr_(backlogIssues, keyResults || []),
    warnings: warnings,
    links: wdBuildLinks_(atl.site, atl.projectKey),
  });
  digest.recipient = sheetConfig.USER_EMAIL || '';
  return digest;
}

/** Sunday trigger entry point: sends the weekly digest to USER_EMAIL (Sheet2). */
function runWeeklyDigest() {
  const digest = wdCollect_();
  if (!digest) {
    Logger.log('Weekly digest: Atlassian is not configured. Not sent.');
    return;
  }
  if (!digest.recipient) {
    Logger.log('Weekly digest: USER_EMAIL is missing in Sheet2. Not sent.');
    return;
  }
  GmailApp.sendEmail(digest.recipient, digest.subject, digest.plain, { htmlBody: digest.html });
  Logger.log('Weekly digest sent: ' + digest.subject);
}

/** Read-only: logs the digest's plain text without sending it. Run from the GAS editor. */
function previewWeeklyDigest() {
  const digest = wdCollect_();
  Logger.log(digest ? digest.subject + '\n\n' + digest.plain : 'Weekly digest: Atlassian is not configured.');
}
