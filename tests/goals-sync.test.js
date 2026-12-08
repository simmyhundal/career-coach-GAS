// Run with: node --test tests/*.test.js
// Loads goals-sync.js into a vm context with stubbed GAS services and client functions. All data here is invented.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..');
const plain = (x) => JSON.parse(JSON.stringify(x));

/** stubs: overrides for client functions (getMonthKeyResults, jiraSearch, setMetricValue, ...). */
function load(stubs) {
  const calls = { logs: [], setMetric: [], jql: [], sheetWrites: [], sleep: [] };
  const ctx = Object.assign({
    console,
    Logger: { log: (m) => calls.logs.push(String(m)) },
    Utilities: { sleep: (ms) => calls.sleep.push(ms) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => ({ AIRTABLE_PAT: 'pat', AIRTABLE_BASE_ID: 'b1', AIRTABLE_BASE_ID_CRM: 'b2' })[k] || null }) },
    atlGetConfig_: () => ({ syncEnabled: true, dryRun: false }),
    getMonthKeyResults: () => [],
    jiraSearch: (jql) => { calls.jql.push(jql); return []; },
    setMetricValue: (id, v) => { calls.setMetric.push([id, v]); return { ok: true }; },
    fetchAirtableRecords: () => [],
    countFrenchJournalEntries: () => 0,
    sumAirtableField: (records, f) => records.reduce((t, r) => t + (Number(r.fields && r.fields[f]) || 0), 0),
    countResponsesUpdatedThisMonth: (records) => records.filter((r) => Number(r.fields && r.fields['Updated Response Modified This Month']) > 0).length,
  }, stubs || {});
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(ROOT, 'goals-sync.js'), 'utf8'), ctx, { filename: 'goals-sync.js' });
  return { ctx, calls };
}

function adf(...lines) {
  const content = [];
  lines.forEach((l, i) => {
    if (i) content.push({ type: 'hardBreak' });
    content.push({ type: 'text', text: l });
  });
  return JSON.stringify({ type: 'doc', version: 1, content: [{ type: 'paragraph', content: content }] });
}

function kr(name, metricName, currentValue, description) {
  return { name: name, description: description || '', metricTargets: [{ metricId: 'm-' + metricName, metricName: metricName, currentValue: currentValue }] };
}

function fakeSheet(rows) {
  const writes = [];
  return {
    writes,
    getDataRange: () => ({ getValues: () => rows }),
    getRange: (r, c) => ({ setValue: (v) => writes.push([r, c, v]) }),
  };
}

const HEADERS = ['Objective', 'Key Results', 'Target', 'Goal', 'Units', 'Running Count'];

// ---------- Mapping tables ----------

test('mapping tables: every sheet KR maps to a metric; table sources are known counters', () => {
  const { ctx } = load();
  // top-level consts are not properties of the vm context; read them by evaluating in it
  const krToMetric = vm.runInContext('GS_SHEET_KR_TO_METRIC', ctx);
  const sources = vm.runInContext('GS_METRIC_SOURCES', ctx);
  assert.equal(Object.keys(krToMetric).length, 18);
  const counters = Object.keys(ctx.gsMakeCounters_());
  Object.values(sources).forEach((s) => assert.ok(s === 'manual' || counters.includes(s), s));
  Object.keys(sources).forEach((m) =>
    assert.ok(Object.values(krToMetric).includes(m), m + ' has no sheet row'));
});

// ---------- Epic parsing ----------

test('epic parsing: plain text, ADF string, ADF with a line before, object, none', () => {
  const { ctx } = load();
  assert.equal(ctx.gsParseEpicKey_('Jira epic: ABC-7'), 'ABC-7');
  assert.equal(ctx.gsParseEpicKey_(adf('Jira epic: ABC-12')), 'ABC-12');
  assert.equal(ctx.gsParseEpicKey_(adf('Roughly 20 mins each.', 'Jira epic: ABC-4')), 'ABC-4');
  assert.equal(ctx.gsParseEpicKey_(JSON.parse(adf('jira epic:abc-9'))), 'ABC-9');
  assert.equal(ctx.gsParseEpicKey_(adf('A daily habit, no tickets.')), null);
  assert.equal(ctx.gsParseEpicKey_(''), null);
  assert.equal(ctx.gsParseEpicKey_(null), null);
  assert.equal(ctx.gsEpicDoneJql_('ABC-4'), 'parent = ABC-4 AND statusCategory = Done AND statusCategoryChangedDate >= startOfMonth()');
});

test('source resolution: manual, table beats epic, epic, none', () => {
  const { ctx } = load();
  assert.deepEqual(plain(ctx.gsResolveSource_('Days with 5+ hrs work', adf('Jira epic: ABC-1'))), { type: 'manual' });
  assert.deepEqual(plain(ctx.gsResolveSource_('Case interviews', adf('Jira epic: ABC-1'))), { type: 'counter', counter: 'soloCaseInterviews' });
  assert.deepEqual(plain(ctx.gsResolveSource_('  case INTERVIEWS ', '')), { type: 'counter', counter: 'soloCaseInterviews' });
  assert.deepEqual(plain(ctx.gsResolveSource_('Cakes baked', adf('Jira epic: ABC-5'))), { type: 'epic', epicKey: 'ABC-5' });
  assert.deepEqual(plain(ctx.gsResolveSource_('Cakes baked', 'no line')), { type: 'none' });
});

// ---------- Diffing ----------

test('diff: only changed numeric values are written; null computed never written', () => {
  const { ctx } = load();
  const metrics = [
    { metricName: 'A', metricId: 'a', currentValue: 2 },
    { metricName: 'B', metricId: 'b', currentValue: 3 },
    { metricName: 'C', metricId: 'c', currentValue: null },
    { metricName: 'D', metricId: 'd', currentValue: 4 },
    { metricName: 'E', metricId: 'e', currentValue: 1 },
  ];
  const plan = plain(ctx.gsPlanGoalsWrites_(metrics, { A: 2, B: 5, C: 0, D: null }));
  assert.deepEqual(plan, [
    { metricName: 'B', metricId: 'b', from: 3, to: 5 },
    { metricName: 'C', metricId: 'c', from: null, to: 0 },
  ]);
  assert.equal(ctx.gsValueChanged_('3', 3), false);
  assert.equal(ctx.gsValueChanged_('', 0), true);
  assert.equal(ctx.gsValueChanged_(1, undefined), false);
});

// ---------- Sheet matching ----------

test('sheet copy: skips totals and blanks, warns on unmapped KRs and missing metrics, only changed cells', () => {
  const { ctx } = load();
  const rows = [
    HEADERS,
    ['Group one', 'Bake cakes', '', '4', '', '1'],
    ['', 'Walk  dogs', '', '2', '', ''],
    ['Subtotal', '2', '', '', '', '0'],
    [],
    ['', 'Paint fences', '', '1', '', '0'],
    ['', 'Mystery row', '', '1', '', '0'],
    ['', 'Knit hats', '', '1', '', '7'],
    ['Total', '18', '', '', '', '0'],
    ['% OKRs Completed', '', '', '', '', '0.00%'],
  ];
  const table = { 'Bake cakes': 'Cakes baked', 'Walk dogs': 'Dogs walked', 'Paint fences': 'Fences painted', 'Knit hats': 'Hats knitted' };
  const values = { 'Cakes baked': 1, 'Dogs walked': 0, 'Hats knitted': null };
  const plan = plain(ctx.gsPlanSheetCopy_(rows, values, table));
  assert.deepEqual(plan.updates, [{ rowNumber: 3, kr: 'Walk  dogs', metricName: 'Dogs walked', from: null, to: 0 }]);
  assert.equal(plan.warnings.length, 2);
  assert.match(plan.warnings[0], /Fences painted/);
  assert.match(plan.warnings[1], /Mystery row/);
});

test('sheet copy: curly apostrophes and case match the table', () => {
  const { ctx } = load();
  const rows = [HEADERS, ['', 'Tell people I’m looking for a PM job', '', '12', '', '1']];
  const plan = plain(ctx.gsPlanSheetCopy_(rows, { 'People told': 2 }));
  assert.deepEqual(plan.updates.map((u) => u.to), [2]);
});

test('sheet copy: missing columns is a warning, not a throw', () => {
  const { ctx } = load();
  const plan = plain(ctx.gsPlanSheetCopy_([['Objective', 'Key Results']], {}));
  assert.equal(plan.updates.length, 0);
  assert.match(plan.warnings[0], /Running Count/);
});

// ---------- End to end with stubs ----------

const MONTH = () => [
  kr('Dec 26 · Bake 3 cakes', 'Cakes baked', 1, adf('Jira epic: ABC-1')),
  kr('Dec 26 · Do 4 case interviews', 'Case interviews', 0, adf('Mixed types.', 'Jira epic: ABC-2')),
  kr('Dec 26 · Work 10 days', 'Days with 5+ hrs work', 3, adf('Daily habit.')),
  kr('Dec 26 · Something new', 'Mystery metric', 0, adf('No line here.')),
];
const SHEET_ROWS = () => [
  HEADERS,
  ['', 'Complete case interviews solo', '', '4', '', '0'],
  ['', '5+ Hours of Work', '', '10', '', '1'],
  ['Subtotal', '2', '', '', '', '0'],
];
const MEETINGS = [{ fields: { Solo_Case_Interview_CM: 1 } }, { fields: { Solo_Case_Interview_CM: 1 } }];

test('sync: writes only changed Goals values, then copies Goals into the sheet', () => {
  const { ctx, calls } = load({
    getMonthKeyResults: MONTH,
    jiraSearch: (jql) => { calls.jql.push(jql); return [{}, {}]; },
    fetchAirtableRecords: () => MEETINGS,
  });
  const sheet = fakeSheet(SHEET_ROWS());
  ctx.syncGoals(sheet);
  assert.deepEqual(calls.jql, ['parent = ABC-1 AND statusCategory = Done AND statusCategoryChangedDate >= startOfMonth()']); // the table beats ABC-2
  assert.deepEqual(calls.setMetric, [['m-Cakes baked', 2], ['m-Case interviews', 2]]);
  assert.deepEqual(calls.sleep, [6000]);
  assert.deepEqual(sheet.writes, [[2, 6, 2], [3, 6, 3]]); // manual metric copied from Goals
  assert.ok(calls.logs.some((l) => /warning: metric "Mystery metric".*no source/.test(l)));
});

test('sync: dry run writes nothing and logs intended changes', () => {
  const { ctx, calls } = load({
    atlGetConfig_: () => ({ syncEnabled: true, dryRun: true }),
    getMonthKeyResults: MONTH,
    jiraSearch: () => [{}, {}],
    fetchAirtableRecords: () => MEETINGS,
    setMetricValue: () => { throw new Error('must not be called'); },
  });
  const sheet = fakeSheet(SHEET_ROWS());
  ctx.syncGoals(sheet);
  assert.equal(sheet.writes.length, 0);
  assert.ok(calls.logs.some((l) => l === 'Goals sync (dry run): would set Goals "Cakes baked" from 1 to 2.'));
  assert.ok(calls.logs.some((l) => /would set sheet row 2 "Complete case interviews solo" from 0 to 2/.test(l)));
});

test('sync: forceDryRun overrides enabled writes', () => {
  const { ctx, calls } = load({ getMonthKeyResults: MONTH, jiraSearch: () => [{}], fetchAirtableRecords: () => MEETINGS });
  const sheet = fakeSheet(SHEET_ROWS());
  ctx.syncGoals(sheet, { forceDryRun: true });
  assert.equal(calls.setMetric.length, 0);
  assert.equal(sheet.writes.length, 0);
});

test('sync: disabled does nothing', () => {
  const { ctx, calls } = load({
    atlGetConfig_: () => ({ syncEnabled: false, dryRun: true }),
    getMonthKeyResults: () => { throw new Error('must not be called'); },
  });
  ctx.syncGoals(fakeSheet(SHEET_ROWS()));
  assert.match(calls.logs[0], /not true\. Skipping/);
});

test('sync: failed reads and writes warn, never write 0, never throw', () => {
  const { ctx, calls } = load({
    getMonthKeyResults: MONTH,
    jiraSearch: () => null,
    fetchAirtableRecords: () => { throw new Error('HTTP 500'); },
    setMetricValue: () => null,
  });
  const sheet = fakeSheet(SHEET_ROWS());
  assert.doesNotThrow(() => ctx.syncGoals(sheet));
  assert.equal(calls.setMetric.length, 0);
  assert.ok(calls.logs.some((l) => /epic ABC-1 .*not found/.test(l)));
  assert.ok(calls.logs.some((l) => /Airtable read of Meetings failed: HTTP 500/.test(l)));
  assert.deepEqual(sheet.writes, [[3, 6, 3]]); // only the manual value, which Goals already holds
});

test('sync: a failed Goals write leaves the sheet on the Goals value', () => {
  const { ctx } = load({
    getMonthKeyResults: () => [kr('Dec 26 · Do 4 case interviews', 'Case interviews', 1, '')],
    fetchAirtableRecords: () => MEETINGS,
    setMetricValue: () => null,
  });
  const sheet = fakeSheet([HEADERS, ['', 'Complete case interviews solo', '', '4', '', '0']]);
  ctx.syncGoals(sheet);
  assert.deepEqual(sheet.writes, [[2, 6, 1]]);
});

test('sync: no key results yet, or a read failure, warns and stops', () => {
  for (const result of [[], null]) {
    const { ctx, calls } = load({ getMonthKeyResults: () => result });
    const sheet = fakeSheet(SHEET_ROWS());
    ctx.syncGoals(sheet);
    assert.equal(sheet.writes.length, 0);
    assert.ok(calls.logs.some((l) => /Goals sync warning/.test(l)));
  }
});

test('sync: an unexpected error is caught', () => {
  const { ctx, calls } = load({ getMonthKeyResults: () => { throw new Error('boom'); } });
  assert.doesNotThrow(() => ctx.syncGoals(fakeSheet(SHEET_ROWS())));
  assert.ok(calls.logs.some((l) => /unexpected error: boom/.test(l)));
});
