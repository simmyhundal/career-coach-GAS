// Run with: node --test tests/*.test.js
// Loads email.js, goals-sync.js and weekly-digest.js into one vm context with stubbed GAS services. All data here is invented.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..');
const plain = (x) => JSON.parse(JSON.stringify(x));

function load(stubs) {
  const calls = { logs: [], sent: [], jql: [], syncOptions: [] };
  const ctx = Object.assign({
    console,
    Logger: { log: (m) => calls.logs.push(String(m)) },
    Utilities: {
      sleep: () => {},
      // Enough of formatDate for the patterns used here; the test clock is UTC.
      formatDate: (d, tz, pattern) => ({ d: String(d.getUTCDate()), yyyy: String(d.getUTCFullYear()), M: String(d.getUTCMonth() + 1) })[pattern],
    },
    Session: { getScriptTimeZone: () => 'UTC' },
    GmailApp: { sendEmail: (to, subject, body, opts) => calls.sent.push({ to, subject, body, html: opts.htmlBody }) },
  }, stubs || {});
  vm.createContext(ctx);
  ['email.js', 'goals-sync.js', 'weekly-digest.js'].forEach((f) => {
    vm.runInContext(fs.readFileSync(path.join(ROOT, f), 'utf8'), ctx, { filename: f });
  });
  Object.assign(ctx, stubs || {}); // stubs win over functions defined in the loaded files
  return { ctx, calls };
}

function metric(name, start, target, current) {
  return { metricName: name, startValue: start, targetValue: target, currentValue: current };
}

const KRS = [
  { name: 'Dec 26 · Tell 12 people', description: 'Jira epic: KAN-4', metricTargets: [metric('People told', 0, 12, 1)] },
  { name: 'Dec 26 · Tailor 5 applications', description: 'Jira epic: KAN-5', metricTargets: [metric('Tailored applications', 0, 5, 5)] },
  { name: 'Dec 26 · Journal in French', description: '', metricTargets: [metric('French journal entries', 0, 14, null)] },
];

function issue(key, summary, parentKey) {
  return { key: key, fields: { summary: summary, parent: parentKey ? { key: parentKey } : undefined } };
}

// ---------- JQL and links ----------

test('JQL: done = stories Done in last 7 days; backlog = open stories outside open/future sprints', () => {
  const { ctx } = load();
  const done = ctx.wdDoneJql_('KAN');
  assert.match(done, /project = "KAN"/);
  assert.match(done, /issuetype = Story/);
  assert.match(done, /statusCategory = Done/);
  assert.match(done, /statusCategoryChangedDate >= -7d/);
  const backlog = ctx.wdBacklogJql_('KAN');
  assert.match(backlog, /statusCategory != Done/);
  assert.match(backlog, /\(sprint is EMPTY OR sprint not in \(openSprints\(\), futureSprints\(\)\)\)/);
});

test('links: built from site and project key; empty when the site is missing', () => {
  const { ctx } = load();
  assert.deepEqual(plain(ctx.wdBuildLinks_('example.atlassian.net', 'KAN')), {
    jira: 'https://example.atlassian.net/browse/KAN',
    goals: 'https://example.atlassian.net/goals',
    issueBase: 'https://example.atlassian.net/browse/',
  });
  assert.deepEqual(plain(ctx.wdBuildLinks_('', 'KAN')), { jira: '', goals: '', issueBase: '' });
});

test('wdDaysInMonth_ and wdStripMonthPrefix_', () => {
  const { ctx } = load();
  assert.equal(ctx.wdDaysInMonth_(2026, 12), 31);
  assert.equal(ctx.wdDaysInMonth_(2028, 2), 29);
  assert.equal(ctx.wdStripMonthPrefix_('Dec 26 · Tell 12 people'), 'Tell 12 people');
  assert.equal(ctx.wdStripMonthPrefix_('Learn PM'), 'Learn PM');
});

// ---------- Pace ----------

test('pace: progress vs expected, behind flag', () => {
  const { ctx } = load();
  const p = plain(ctx.wdPace_(metric('x', 0, 12, 1), 7, 31));
  assert.equal(p.progressPct, 8);
  assert.equal(p.expectedPct, 23);
  assert.equal(p.behind, true);
  assert.equal(p.hasValue, true);

  const ahead = ctx.wdPace_(metric('x', 0, 5, 2), 7, 31);
  assert.equal(ahead.progressPct, 40);
  assert.equal(ahead.behind, false);

  const done = ctx.wdPace_(metric('x', 0, 5, 5), 31, 31);
  assert.equal(done.progressPct, 100);
  assert.equal(done.behind, false);
});

test('pace: non-zero start, null current, target equal to start, missing target', () => {
  const { ctx } = load();
  assert.equal(ctx.wdPace_(metric('x', 10, 20, 15), 15, 30).progressPct, 50);

  const none = ctx.wdPace_(metric('x', 0, 14, null), 7, 31);
  assert.equal(none.hasValue, false);
  assert.equal(none.current, 0);
  assert.equal(none.progressPct, 0);
  assert.equal(none.behind, true);

  assert.equal(ctx.wdPace_(metric('x', 3, 3, 3), 7, 31).progressPct, 100);
  assert.equal(ctx.wdPace_(metric('x', 3, 3, 2), 7, 31).progressPct, 0);

  const noTarget = ctx.wdPace_(metric('x', 0, null, 2), 7, 31);
  assert.equal(noTarget.progressPct, null);
  assert.equal(noTarget.behind, false);

  // Day 1: nothing expected yet, so nothing is behind.
  assert.equal(ctx.wdPace_(metric('x', 0, 5, 0), 0, 31).behind, false);
});

test('KR rows: one per metric, behind ones first, month prefix stripped', () => {
  const { ctx } = load();
  const rows = plain(ctx.wdBuildKrRows_(KRS, 7, 31));
  assert.deepEqual(rows.map((r) => [r.krName, r.behind]), [
    ['Tell 12 people', true],
    ['Journal in French', true],
    ['Tailor 5 applications', false],
  ]);
});

// ---------- Grouping ----------

test('grouping: stories go under their KR via the epic line; unknown epics and no parent go to Other, last', () => {
  const { ctx } = load();
  const groups = plain(ctx.wdGroupByKr_([
    issue('KAN-30', 'Something else', 'KAN-99'),
    issue('KAN-24', 'Apply: Acme PM', 'KAN-5'),
    issue('KAN-23', 'Told someone', 'KAN-4'),
    issue('KAN-22', 'No parent'),
    issue('KAN-21', 'Apply: Beta PM', 'KAN-5'),
  ], KRS));
  assert.deepEqual(groups.map((g) => [g.group, g.stories.map((s) => s.key)]), [
    ['Tailor 5 applications', ['KAN-24', 'KAN-21']],
    ['Tell 12 people', ['KAN-23']],
    ['Other', ['KAN-30', 'KAN-22']],
  ]);
  assert.deepEqual(plain(ctx.wdGroupByKr_([], KRS)), []);
  assert.deepEqual(plain(ctx.wdGroupByKr_(null, KRS)), []);
});

// ---------- Rendering ----------

function sampleData(ctx, overrides) {
  return Object.assign({
    dateLabel: 'December 6, 2026',
    done: ctx.wdGroupByKr_([issue('KAN-24', 'Apply: <Acme> & "Co"', 'KAN-5')], KRS),
    krRows: ctx.wdBuildKrRows_(KRS, 6, 31),
    expectedPct: 19,
    backlog: ctx.wdGroupByKr_([issue('KAN-40', 'Call a clinician', 'KAN-4')], KRS),
    warnings: ['sheet KR "X" has no Goals metric mapping.'],
    links: ctx.wdBuildLinks_('example.atlassian.net', 'KAN'),
  }, overrides || {});
}

test('plain text: four sections, warnings and links', () => {
  const { ctx } = load();
  const d = ctx.wdBuildDigest_(sampleData(ctx));
  assert.equal(d.subject, 'Weekly Career Plan: December 6, 2026');
  assert.match(d.plain, /DONE THIS WEEK \(1\)\n  Tailor 5 applications\n    - KAN-24 Apply: <Acme> & "Co"/);
  assert.match(d.plain, /KEY RESULTS \(19% of the month gone; 2 behind pace\)/);
  assert.match(d.plain, /\[BEHIND\] Tell 12 people: 1 \/ 12 = 8%, expected 19%/);
  assert.match(d.plain, /Journal in French: 0 \/ 14 \(no value yet\) = 0%/);
  assert.match(d.plain, /  Tailor 5 applications: 5 \/ 5 = 100%, expected 19%/);
  assert.match(d.plain, /SUGGESTED FOR NEXT SPRINT \(1 open stories not in a sprint\)\n  Tell 12 people\n    - KAN-40 Call a clinician/);
  assert.match(d.plain, /SYNC WARNINGS \(1\)\n  - sheet KR "X" has no Goals metric mapping\./);
  assert.match(d.plain, /Jira: https:\/\/example\.atlassian\.net\/browse\/KAN/);
  assert.match(d.plain, /Goals: https:\/\/example\.atlassian\.net\/goals/);
});

test('plain text: empty sections, no warnings, unreadable sources, no site', () => {
  const { ctx } = load();
  const empty = ctx.wdBuildDigest_(sampleData(ctx, { done: [], backlog: [], krRows: [], warnings: [] })).plain;
  assert.match(empty, /Nothing moved to Done in the last 7 days\./);
  assert.match(empty, /None: every open story is already in a sprint\./);
  assert.match(empty, /No key results for this month yet\./);
  assert.doesNotMatch(empty, /SYNC WARNINGS/);

  const failed = ctx.wdBuildDigest_(sampleData(ctx, { done: null, backlog: null, krRows: null, links: ctx.wdBuildLinks_('', 'KAN') })).plain;
  assert.equal((failed.match(/Could not read Jira/g) || []).length, 2);
  assert.match(failed, /Could not read Goals/);
  assert.match(failed, /Jira: not set \(ATLASSIAN_SITE\)/);
});

test('HTML: Jira text is escaped, issue keys link to the site, behind rows flagged', () => {
  const { ctx } = load();
  const html = ctx.wdBuildDigest_(sampleData(ctx)).html;
  assert.match(html, /Apply: &lt;Acme&gt; &amp; &quot;Co&quot;/);
  assert.doesNotMatch(html, /<Acme>/);
  assert.match(html, /<a href="https:\/\/example\.atlassian\.net\/browse\/KAN-24"[^>]*>KAN-24<\/a>/);
  assert.match(html, /&#9888; Tell 12 people/);
  assert.match(html, /href="https:\/\/example\.atlassian\.net\/goals"/);
  assert.match(html, /Sync warnings \(1\)/);
  assert.match(html, /has no Goals metric mapping/);
});

test('HTML: unreadable and empty sections, no links without a site, nothing throws on odd values', () => {
  const { ctx } = load();
  const html = ctx.wdBuildDigest_(sampleData(ctx, {
    done: null, krRows: null, backlog: [], warnings: [], links: ctx.wdBuildLinks_('', 'KAN'),
  })).html;
  assert.match(html, /Could not read Jira/);
  assert.match(html, /Could not read Goals/);
  assert.doesNotMatch(html, /href=/);
  assert.doesNotMatch(html, /Sync warnings/);

  const odd = ctx.wdGroupByKr_([{ key: 'KAN-1', fields: { summary: null } }, {}], KRS);
  assert.doesNotThrow(() => ctx.wdBuildDigest_(sampleData(ctx, { done: odd })));
});

// ---------- GAS-bound flow (stubs only) ----------

let flowCtx = null;
function loadFlow(stubs) {
  const env = load(stubs);
  flowCtx = env.ctx;
  return env;
}

function flowStubs(calls, overrides) {
  return Object.assign({
    atlGetConfig_: () => ({ site: 'example.atlassian.net', projectKey: 'KAN' }),
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSheetByName: () => ({ getRange: () => ({ getValues: () => [['USER_EMAIL', 'me@example.com'], ['OKR_SHEET_ID', 'sheet']] }) }) }) },
    getCurrentOKRSheet: () => ({ fake: true }),
    // ctx is filled in by loadFlow so the stub can call the real gsWarn_ from goals-sync.js.
    syncGoals: (sheet, options) => { calls.syncOptions.push(options); flowCtx.gsWarn_('test warning'); },
    getMonthKeyResults: () => KRS,
    jiraSearch: (jql) => { calls.jql.push(jql); return jql.indexOf('statusCategory = Done') !== -1 ? [issue('KAN-24', 'Apply: Acme', 'KAN-5')] : []; },
  }, overrides || {});
}

test('runWeeklyDigest: dry-run sync for warnings, sends one email with all sections', () => {
  const calls = { syncOptions: [], jql: [] };
  const env = loadFlow(flowStubs(calls));
  // Fix the clock: Sunday Dec 6, 2026.
  vm.runInContext('Date = (function (D) { function F(...a) { return a.length ? new D(...a) : new D(Date.UTC(2026, 11, 6, 17)); } F.UTC = D.UTC; F.prototype = D.prototype; return F; })(Date);', env.ctx);
  env.ctx.runWeeklyDigest();
  assert.deepEqual(plain(calls.syncOptions), [{ forceDryRun: true }]);
  assert.equal(calls.jql.length, 2);
  assert.equal(env.calls.sent.length, 1);
  const mail = env.calls.sent[0];
  assert.equal(mail.to, 'me@example.com');
  assert.equal(mail.subject, 'Weekly Career Plan: December 6, 2026');
  assert.match(mail.body, /DONE THIS WEEK \(1\)/);
  assert.match(mail.body, /KEY RESULTS \(19% of the month gone/);
  assert.match(mail.body, /SUGGESTED FOR NEXT SPRINT \(0/);
  assert.match(mail.body, /SYNC WARNINGS \(1\)\n  - test warning/);
  assert.match(mail.html, /Weekly Career Plan/);
});

test('runWeeklyDigest: sends nothing without Atlassian config or USER_EMAIL; preview never sends', () => {
  const calls = { syncOptions: [], jql: [] };
  const noAtl = loadFlow(flowStubs(calls, { atlGetConfig_: () => null }));
  noAtl.ctx.runWeeklyDigest();
  assert.equal(noAtl.calls.sent.length, 0);

  const noEmail = loadFlow(flowStubs(calls, {
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSheetByName: () => null }) },
  }));
  noEmail.ctx.runWeeklyDigest();
  assert.equal(noEmail.calls.sent.length, 0);
  assert.ok(noEmail.calls.logs.some((l) => /USER_EMAIL is missing/.test(l)));

  const preview = loadFlow(flowStubs(calls));
  preview.ctx.previewWeeklyDigest();
  assert.equal(preview.calls.sent.length, 0);
  assert.ok(preview.calls.logs.some((l) => /DONE THIS WEEK/.test(l)));
});

test('goals-sync: getGoalsSyncWarnings returns copies of logged warnings', () => {
  const { ctx, calls } = load();
  ctx.gsWarn_('first');
  ctx.gsWarn_('second');
  const w = ctx.getGoalsSyncWarnings();
  assert.deepEqual(plain(w), ['first', 'second']);
  w.push('mutated');
  assert.deepEqual(plain(ctx.getGoalsSyncWarnings()), ['first', 'second']);
  assert.ok(calls.logs.includes('Goals sync warning: first'));
});
