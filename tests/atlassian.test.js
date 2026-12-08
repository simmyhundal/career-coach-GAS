// Run with: node --test tests/*.test.js
// Loads the GAS files into a vm context with stubbed Google services. All data here is invented.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..');
const FAKE_PROPS = {
  ATLASSIAN_SITE: 'https://example.atlassian.net/',
  ATLASSIAN_EMAIL: 'someone@example.com',
  ATLASSIAN_API_TOKEN: 'fake-token',
  ATLASSIAN_CLOUD_ID: 'fake-cloud',
};

function response(status, body, headers) {
  return {
    getResponseCode: () => status,
    getContentText: () => (typeof body === 'string' ? body : JSON.stringify(body)),
    getHeaders: () => headers || {},
  };
}

/** Loads atlassian.js with stubs. `responses` is a queue of responses (or Errors to throw). */
function load(props, responses) {
  const calls = { fetch: [], sleep: [], logs: [] };
  const queue = (responses || []).slice();
  const ctx = {
    console,
    PropertiesService: { getScriptProperties: () => ({ getProperties: () => Object.assign({}, props) }) },
    UrlFetchApp: {
      fetch: (url, opts) => {
        calls.fetch.push({ url, opts });
        const next = queue.shift();
        if (next instanceof Error) throw next;
        if (!next) throw new Error('no stubbed response left');
        return next;
      },
    },
    Utilities: {
      sleep: (ms) => calls.sleep.push(ms),
      base64Encode: (s) => Buffer.from(s).toString('base64'),
      formatDate: (d) => d.toISOString().slice(0, 7), // tests pass UTC dates
    },
    Session: { getScriptTimeZone: () => 'America/Los_Angeles' },
    Logger: { log: (m) => calls.logs.push(String(m)) },
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(ROOT, 'atlassian.js'), 'utf8'), ctx, { filename: 'atlassian.js' });
  return { ctx, calls };
}

test('all GAS files load together in one scope (no duplicate globals)', () => {
  const ctx = vm.createContext({});
  const files = fs.readdirSync(ROOT).filter((f) => f.endsWith('.js'));
  assert.ok(files.includes('atlassian.js'));
  const combined = files.map((f) => fs.readFileSync(path.join(ROOT, f), 'utf8')).join('\n;\n');
  assert.doesNotThrow(() => vm.runInContext(combined, ctx));
});

test('config: missing required keys are reported', () => {
  const { ctx } = load({});
  const r = ctx.atlParseConfig_({ ATLASSIAN_SITE: 'x' });
  assert.equal(r.ok, false);
  assert.deepEqual([...r.missing], ['ATLASSIAN_EMAIL', 'ATLASSIAN_API_TOKEN', 'ATLASSIAN_CLOUD_ID']);
});

test('config: defaults are project KAN and dry run on', () => {
  const { ctx } = load({});
  const r = ctx.atlParseConfig_(FAKE_PROPS);
  assert.equal(r.ok, true);
  assert.equal(r.config.site, 'example.atlassian.net');
  assert.equal(r.config.projectKey, 'KAN');
  assert.equal(r.config.syncEnabled, false);
  assert.equal(r.config.dryRun, true);
});

test('config: dry run truth table', () => {
  const { ctx } = load({});
  const dry = (sync, dryRun) =>
    ctx.atlParseConfig_(Object.assign({}, FAKE_PROPS, { ATLASSIAN_SYNC_ENABLED: sync, ATLASSIAN_DRY_RUN: dryRun })).config.dryRun;
  assert.equal(dry(undefined, undefined), true);
  assert.equal(dry('false', 'false'), true);
  assert.equal(dry('true', undefined), false);
  assert.equal(dry('TRUE', 'false'), false);
  assert.equal(dry('true', 'true'), true);
});

test('jira url: encodes jql, fields and page token', () => {
  const { ctx } = load({});
  const url = ctx.atlBuildJiraSearchUrl_('example.atlassian.net', 'project = "KAN"', ['summary', 'status'], 'tok/1=', 50);
  assert.equal(
    url,
    'https://example.atlassian.net/rest/api/3/search/jql?jql=project%20%3D%20%22KAN%22&fields=summary%2Cstatus&maxResults=50&nextPageToken=tok%2F1%3D'
  );
  assert.ok(!ctx.atlBuildJiraSearchUrl_('s', 'x', null, null).includes('nextPageToken'));
});

test('retry: only 429, capped tries, Retry-After honoured case-insensitively and capped', () => {
  const { ctx } = load({});
  assert.equal(ctx.atlRetryDelayMs_(200, {}, 1), -1);
  assert.equal(ctx.atlRetryDelayMs_(500, {}, 1), -1);
  assert.equal(ctx.atlRetryDelayMs_(503, { 'Retry-After': '2' }, 1), -1);
  assert.equal(ctx.atlRetryDelayMs_(429, { 'Retry-After': '3' }, 1), 3000);
  assert.equal(ctx.atlRetryDelayMs_(429, { 'retry-after': '4' }, 2), 4000);
  assert.equal(ctx.atlRetryDelayMs_(429, {}, 1), 2000);
  assert.equal(ctx.atlRetryDelayMs_(429, {}, 2), 4000);
  assert.equal(ctx.atlRetryDelayMs_(429, { 'Retry-After': '600' }, 1), 30000);
  assert.equal(ctx.atlRetryDelayMs_(429, { 'Retry-After': '1' }, 3), -1);
});

test('month prefix: Dec 26 and year rollover, with middle dot', () => {
  const { ctx } = load({});
  assert.equal(ctx.atlMonthPrefix_('2026-12'), 'Dec 26 · ');
  assert.equal(ctx.atlMonthPrefix_('2027-01'), 'Jan 27 · ');
  assert.equal(ctx.atlMonthPrefix_('bad'), null);
});

test('KR mapping: filters by prefix, drops archived and objectives, maps null snapshot', () => {
  const { ctx } = load({});
  const nodes = [
    { id: 'ari:cloud:townsquare:FAKE:goal/1', key: 'FAKE-1', name: 'Some objective', isArchived: false, metricTargets: { edges: [] } },
    {
      id: 'ari:cloud:townsquare:FAKE:goal/2', key: 'FAKE-2', name: 'Dec 26 · Bake 3 cakes', isArchived: false, description: 'Jira epic: FAKE-90',
      metricTargets: { edges: [{ node: { id: 'mt-2', startValue: 0, targetValue: 3, snapshotValue: { value: 1 }, metric: { id: 'm-2', name: 'Cakes baked', type: 'NUMERIC' } } }] },
    },
    {
      id: 'ari:cloud:townsquare:FAKE:goal/3', key: 'FAKE-3', name: 'Dec 26 · Walk 10 km', isArchived: false,
      metricTargets: { edges: [{ node: { id: 'mt-3', startValue: 0, targetValue: 10, snapshotValue: null, metric: { id: 'm-3', name: 'Km walked', type: 'NUMERIC' } } }] },
    },
    { id: 'g4', key: 'FAKE-4', name: 'Dec 26 · Old one', isArchived: true, metricTargets: { edges: [] } },
    { id: 'g5', key: 'FAKE-5', name: 'Nov 26 · Last month', isArchived: false, metricTargets: { edges: [] } },
    { id: 'g6', key: 'FAKE-6', name: 'Dec 26 - wrong separator', isArchived: false, metricTargets: { edges: [] } },
  ];
  const out = JSON.parse(JSON.stringify(ctx.atlMapMonthKeyResults_(nodes, 'Dec 26 · ')));
  assert.deepEqual(out.map((k) => k.key), ['FAKE-2', 'FAKE-3']);
  assert.deepEqual(out[0].metricTargets[0], {
    metricTargetId: 'mt-2', metricId: 'm-2', metricName: 'Cakes baked', metricType: 'NUMERIC',
    startValue: 0, targetValue: 3, currentValue: 1,
  });
  assert.equal(out[1].metricTargets[0].currentValue, null);
  assert.equal(out[0].description, 'Jira epic: FAKE-90');
  assert.equal(out[1].description, '');
});

test('missing config: public functions log and return null without fetching', () => {
  const { ctx, calls } = load({});
  assert.equal(ctx.atlassianGraphQL('Q', 'query Q { x }', {}), null);
  assert.equal(ctx.jiraSearch('project = KAN', ['summary']), null);
  assert.equal(ctx.getMonthKeyResults(new Date('2026-12-07T12:00:00Z')), null);
  assert.equal(ctx.setMetricValue('m-1', 3), null);
  assert.doesNotThrow(() => ctx.previewAtlassian());
  assert.equal(calls.fetch.length, 0);
  assert.ok(calls.logs.some((l) => l.includes('missing Script Properties')));
});

test('graphql: requires an operation name', () => {
  const { ctx, calls } = load(FAKE_PROPS);
  assert.equal(ctx.atlassianGraphQL('', 'query { x }'), null);
  assert.equal(calls.fetch.length, 0);
});

test('graphql: posts named operation with basic auth to the gateway', () => {
  const { ctx, calls } = load(FAKE_PROPS, [response(200, { data: { ok: 1 } })]);
  const r = ctx.atlassianGraphQL('Q', 'query Q { ok }', { a: 1 });
  assert.equal(r.data.ok, 1);
  assert.equal(r.errors, null);
  const { url, opts } = calls.fetch[0];
  assert.equal(url, 'https://example.atlassian.net/gateway/api/graphql');
  assert.equal(opts.method, 'post');
  assert.equal(opts.muteHttpExceptions, true);
  assert.equal(opts.headers.Authorization, 'Basic ' + Buffer.from('someone@example.com:fake-token').toString('base64'));
  assert.deepEqual(JSON.parse(opts.payload), { operationName: 'Q', query: 'query Q { ok }', variables: { a: 1 } });
});

test('graphql: returns errors from 200 with partial data and from 400', () => {
  const { ctx } = load(FAKE_PROPS, [
    response(200, { data: { a: 1 }, errors: [{ message: 'partial' }] }),
    response(400, { errors: [{ message: 'bad' }] }),
    response(500, 'not json'),
  ]);
  const a = ctx.atlassianGraphQL('Q', 'q');
  assert.equal(a.data.a, 1);
  assert.equal(a.errors[0].message, 'partial');
  assert.equal(ctx.atlassianGraphQL('Q', 'q').errors[0].message, 'bad');
  const c = ctx.atlassianGraphQL('Q', 'q');
  assert.equal(c.data, null);
  assert.equal(c.errors[0].message, 'HTTP 500');
});

test('graphql: retries 429 with Retry-After, then succeeds', () => {
  const { ctx, calls } = load(FAKE_PROPS, [response(429, '', { 'Retry-After': '2' }), response(200, { data: { ok: true } })]);
  assert.equal(ctx.atlassianGraphQL('Q', 'q').data.ok, true);
  assert.equal(calls.fetch.length, 2);
  assert.deepEqual(calls.sleep, [2000]);
});

test('graphql: gives up after 3 tries on 429, never retries 5xx', () => {
  const a = load(FAKE_PROPS, [response(429, ''), response(429, ''), response(429, ''), response(200, {})]);
  const r = a.ctx.atlassianGraphQL('Q', 'q');
  assert.equal(r.status, 429);
  assert.equal(a.calls.fetch.length, 3);
  assert.deepEqual(a.calls.sleep, [2000, 4000]);

  const b = load(FAKE_PROPS, [response(503, ''), response(200, {})]);
  assert.equal(b.ctx.atlassianGraphQL('Q', 'q').status, 503);
  assert.equal(b.calls.fetch.length, 1);
  assert.equal(b.calls.sleep.length, 0);
});

test('graphql: network error is caught and returns null', () => {
  const { ctx } = load(FAKE_PROPS, [new Error('DNS error')]);
  assert.equal(ctx.atlassianGraphQL('Q', 'q'), null);
});

test('jiraSearch: follows nextPageToken until isLast', () => {
  const { ctx, calls } = load(FAKE_PROPS, [
    response(200, { issues: [{ key: 'X-1' }, { key: 'X-2' }], nextPageToken: 'p2', isLast: false }),
    response(200, { issues: [{ key: 'X-3' }], isLast: true }),
  ]);
  const issues = ctx.jiraSearch('project = X', ['summary']);
  assert.deepEqual([...issues].map((i) => i.key), ['X-1', 'X-2', 'X-3']);
  assert.equal(calls.fetch.length, 2);
  assert.ok(calls.fetch[0].url.includes('/rest/api/3/search/jql?'));
  assert.ok(!calls.fetch[0].url.includes('nextPageToken'));
  assert.ok(calls.fetch[1].url.includes('nextPageToken=p2'));
});

test('jiraSearch: stops when no token is returned; returns null on HTTP error', () => {
  const a = load(FAKE_PROPS, [response(200, { issues: [{ key: 'X-1' }] })]);
  assert.equal(a.ctx.jiraSearch('x').length, 1);
  const b = load(FAKE_PROPS, [response(410, { errorMessages: ['gone'] })]);
  assert.equal(b.ctx.jiraSearch('x'), null);
});

test('getMonthKeyResults: pages through goals_search and filters on the month prefix', () => {
  const page = (edges, hasNextPage, endCursor) =>
    response(200, { data: { goals_search: { pageInfo: { hasNextPage, endCursor }, edges } } });
  const kr = (key, name) => ({ node: { id: 'id-' + key, key, name, isArchived: false, metricTargets: { edges: [] } } });
  const { ctx, calls } = load(FAKE_PROPS, [
    page([kr('F-1', 'Dec 26 · One'), kr('F-2', 'Objective')], true, 'c1'),
    page([kr('F-3', 'Dec 26 · Three')], false, null),
  ]);
  const out = ctx.getMonthKeyResults(new Date('2026-12-07T12:00:00Z'));
  assert.deepEqual([...out].map((k) => k.key), ['F-1', 'F-3']);
  const v1 = JSON.parse(calls.fetch[0].opts.payload).variables;
  assert.equal(v1.containerId, 'ari:cloud:townsquare::site/fake-cloud');
  assert.equal(v1.searchString, 'Dec 26');
  assert.equal(v1.after, null);
  assert.equal(JSON.parse(calls.fetch[1].opts.payload).variables.after, 'c1');
});

test('setMetricValue: default properties are dry run and make no request', () => {
  const { ctx, calls } = load(FAKE_PROPS);
  assert.deepEqual(JSON.parse(JSON.stringify(ctx.setMetricValue('m-1', 4))), { dryRun: true });
  assert.equal(calls.fetch.length, 0);
});

test('setMetricValue: sync on + dry run on still makes no request', () => {
  const { ctx, calls } = load(Object.assign({}, FAKE_PROPS, { ATLASSIAN_SYNC_ENABLED: 'true', ATLASSIAN_DRY_RUN: 'true' }));
  assert.equal(ctx.setMetricValue('m-1', 4).dryRun, true);
  assert.equal(calls.fetch.length, 0);
});

test('setMetricValue: when enabled, sends the mutation and checks success/errors', () => {
  const props = Object.assign({}, FAKE_PROPS, { ATLASSIAN_SYNC_ENABLED: 'true' });
  const ok = load(props, [response(200, { data: { goals_createMetricValue: { success: true, errors: [], metricValue: { id: 'mv-1' } } } })]);
  assert.equal(ok.ctx.setMetricValue('m-1', '4').metricValueId, 'mv-1');
  const body = JSON.parse(ok.calls.fetch[0].opts.payload);
  assert.equal(body.operationName, 'SetMetricValue');
  assert.deepEqual(body.variables, { input: { metricId: 'm-1', value: 4 } });

  const fail = load(props, [response(200, { data: { goals_createMetricValue: { success: false, errors: [{ message: 'nope' }] } } })]);
  assert.equal(fail.ctx.setMetricValue('m-1', 4), null);
  assert.ok(fail.calls.logs.some((l) => l.includes('nope')));

  const bad = load(props);
  assert.equal(bad.ctx.setMetricValue('m-1', 'abc'), null);
  assert.equal(bad.ctx.setMetricValue('', 1), null);
  assert.equal(bad.calls.fetch.length, 0);
});

test('previewAtlassian: never logs secrets or the site', () => {
  const { ctx, calls } = load(FAKE_PROPS, [
    response(200, { data: { goals_search: { pageInfo: { hasNextPage: false }, edges: [] } } }),
    response(200, { issues: [], isLast: true }),
  ]);
  ctx.previewAtlassian();
  const all = calls.logs.join('\n');
  for (const secret of ['fake-token', 'someone@example.com', 'example.atlassian.net', 'fake-cloud']) {
    assert.ok(!all.includes(secret), 'leaked ' + secret);
  }
  assert.ok(calls.fetch.every((c) => c.opts.method !== 'post' || !JSON.parse(c.opts.payload).query.includes('mutation')));
});
