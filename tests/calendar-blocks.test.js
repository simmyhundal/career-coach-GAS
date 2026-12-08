// Run with: node --test tests/*.test.js
// Loads calendar-blocks.js into a vm context with stubbed GAS services. All data here is invented.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..');
const plain = (x) => JSON.parse(JSON.stringify(x));
const MIN = 60 * 1000;
const T0 = Date.UTC(2026, 11, 7, 17, 0); // fixed "09:00" anchor; pure helpers work in epoch ms
const at = (mins) => T0 + mins * MIN;

function fakeEvent(store, title, start, end, opts) {
  const tags = {};
  const ev = {
    title, start, end, description: (opts && opts.description) || '', tags,
    getTag: (k) => (k in tags ? tags[k] : null),
    setTag: (k, v) => { tags[k] = v; },
    getStartTime: () => new Date(start),
    deleteEvent: () => { store.deleted.push(title); store.events.splice(store.events.indexOf(ev), 1); },
  };
  return ev;
}

function fakeCalendar(id) {
  const store = { id, events: [], deleted: [], created: [] };
  store.api = {
    getId: () => id,
    getEvents: (from, to) => store.events.filter((e) => e.end > from.getTime() && e.start < to.getTime()),
    createEvent: (title, s, e, opts) => {
      const ev = fakeEvent(store, title, s.getTime(), e.getTime(), opts);
      store.events.push(ev);
      store.created.push(ev);
      return ev;
    },
  };
  return store;
}

/** env: {props, issues, busy, now, owned: fakeCalendar|null} */
function load(env) {
  const e = env || {};
  const calls = { logs: [], jql: [], createdCalendars: [], freebusyItems: null };
  const ctx = {
    console,
    Date: class extends Date { static now() { return e.now !== undefined ? e.now : at(0); } },
    Logger: { log: (m) => calls.logs.push(String(m)) },
    PropertiesService: { getScriptProperties: () => ({ getProperties: () => Object.assign({}, e.props) }) },
    atlGetConfig_: () => ({ site: 'example.atlassian.net', projectKey: 'ABC' }),
    jiraSearch: (jql) => { calls.jql.push(jql); return e.issues === undefined ? [] : e.issues; },
    getWorkdayRange: () => ({ start: new Date(at(0)), end: new Date(at(8 * 60)) }),
    getCalendarIds: () => ['primary', 'coach-cal'],
    formatEventTimeRange: (s, en) => s.toISOString() + '-' + en.toISOString(),
    Calendar: { Freebusy: { query: (req) => {
      calls.freebusyItems = req.items.map((i) => i.id);
      return { calendars: { primary: { busy: e.busy || [] } } };
    } } },
    CalendarApp: {
      getOwnedCalendarsByName: () => (e.owned ? [e.owned.api] : []),
      createCalendar: (name) => {
        calls.createdCalendars.push(name);
        e.owned = fakeCalendar('coach-cal');
        return e.owned.api;
      },
    },
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(ROOT, 'calendar-blocks.js'), 'utf8'), ctx, { filename: 'calendar-blocks.js' });
  return { ctx, calls, env: e };
}

const issue = (key, summary, secs) => ({ key, fields: { summary, timeoriginalestimate: secs === undefined ? null : secs } });

// ---------- Pure helpers ----------

test('cbParseFlags_: off by default, case-insensitive', () => {
  const { ctx } = load();
  assert.deepEqual(plain(ctx.cbParseFlags_({})), { enabled: false, dryRun: false });
  assert.deepEqual(plain(ctx.cbParseFlags_({ CALENDAR_BLOCKS_ENABLED: ' TRUE ', ATLASSIAN_DRY_RUN: 'True' })), { enabled: true, dryRun: true });
});

test('cbSprintJql_: open sprint, not done, rank order', () => {
  const { ctx } = load();
  const jql = ctx.cbSprintJql_('ABC');
  assert.match(jql, /project = "ABC"/);
  assert.match(jql, /sprint in openSprints\(\)/);
  assert.match(jql, /statusCategory != Done/);
  assert.match(jql, /ORDER BY Rank ASC$/);
});

test('cbFreeSlots_: merges overlapping busy blocks and keeps gaps', () => {
  const { ctx } = load();
  const busy = [
    { start: new Date(at(60)).toISOString(), end: new Date(at(120)).toISOString() },
    { start: at(90), end: at(150) }, // overlaps the first
    { start: at(300), end: at(330) },
  ];
  assert.deepEqual(plain(ctx.cbFreeSlots_(busy, at(0), at(480), at(0))), [
    { start: at(0), end: at(60) },
    { start: at(150), end: at(300) },
    { start: at(330), end: at(480) },
  ]);
});

test('cbFreeSlots_: clips to now and drops gaps under 15 min', () => {
  const { ctx } = load();
  const busy = [{ start: at(100), end: at(200) }, { start: at(210), end: at(400) }];
  assert.deepEqual(plain(ctx.cbFreeSlots_(busy, at(0), at(480), at(50))), [
    { start: at(50), end: at(100) },
    { start: at(400), end: at(480) },
  ]);
});

test('cbFreeSlots_: busy past the day end and an empty day', () => {
  const { ctx } = load();
  assert.deepEqual(plain(ctx.cbFreeSlots_([{ start: at(400), end: at(600) }], at(0), at(480), at(0))), [{ start: at(0), end: at(400) }]);
  assert.deepEqual(plain(ctx.cbFreeSlots_([], at(0), at(480))), [{ start: at(0), end: at(480) }]);
  assert.deepEqual(plain(ctx.cbFreeSlots_([], at(0), at(480), at(500))), []);
});

test('cbSelectStories_: seconds to minutes, default 60, keeps order', () => {
  const { ctx } = load();
  const out = plain(ctx.cbSelectStories_([issue('ABC-2', 'Second', 5400), issue('ABC-1', '  First ', null), issue('ABC-3', '', 0)]));
  assert.deepEqual(out.map((s) => [s.key, s.summary, s.minutes, s.estimated]), [
    ['ABC-2', 'Second', 90, true],
    ['ABC-1', 'First', 60, false],
    ['ABC-3', 'ABC-3', 60, false],
  ]);
});

test('cbFillSlots_: earliest fitting slot, packs back to back', () => {
  const { ctx } = load();
  const slots = [{ start: at(0), end: at(60) }, { start: at(120), end: at(300) }];
  const stories = [{ key: 'A', summary: 'a', minutes: 90 }, { key: 'B', summary: 'b', minutes: 30 }, { key: 'C', summary: 'c', minutes: 60 }];
  const out = plain(ctx.cbFillSlots_(slots, stories, 3));
  assert.deepEqual(out.blocks.map((b) => [b.key, b.start, b.end]), [
    ['A', at(120), at(210)],
    ['B', at(0), at(30)],
    ['C', at(210), at(270)],
  ]);
  assert.deepEqual(out.skipped, []);
});

test('cbFillSlots_: skips a story too long for any slot, later shorter one still placed', () => {
  const { ctx } = load();
  const out = plain(ctx.cbFillSlots_([{ start: at(0), end: at(60) }], [
    { key: 'BIG', summary: 'big', minutes: 120 },
    { key: 'S', summary: 's', minutes: 45 },
  ]));
  assert.deepEqual(out.blocks.map((b) => b.key), ['S']);
  assert.deepEqual(out.skipped.map((s) => s.key), ['BIG']);
});

test('cbFillSlots_: caps at 3 stories by default', () => {
  const { ctx } = load();
  const stories = ['A', 'B', 'C', 'D'].map((k) => ({ key: k, summary: k, minutes: 30 }));
  const out = plain(ctx.cbFillSlots_([{ start: at(0), end: at(480) }], stories));
  assert.deepEqual(out.blocks.map((b) => b.key), ['A', 'B', 'C']);
});

test('cbEventsToReplace_: only tagged events starting in the window', () => {
  const { ctx } = load();
  const events = [
    { id: 1, tag: 'ABC-1', start: at(60) },
    { id: 2, tag: null, start: at(60) },        // not ours
    { id: 3, tag: 'ABC-2', start: at(-30) },    // already started: keep
    { id: 4, tag: 'ABC-3', start: at(480) },    // after the day: keep
    { id: 5, tag: '', start: at(100) },         // empty tag: not ours
  ];
  assert.deepEqual(plain(ctx.cbEventsToReplace_(events, at(0), at(480))).map((e) => e.id), [1]);
});

test('cbEventDescription_: Jira link from config, estimate, marker', () => {
  const { ctx } = load();
  assert.equal(ctx.cbEventDescription_('example.atlassian.net', { key: 'ABC-1', minutes: 45 }),
    'https://example.atlassian.net/browse/ABC-1\nEstimate: 45 min\n[coach-plan ABC-1]');
});

// ---------- GAS-bound flow ----------

const ISSUES = [issue('ABC-1', 'Write spec', 3600), issue('ABC-2', 'Fix bug', 1800)];

test('syncCalendarBlocks: disabled by default, calls nothing', () => {
  const { ctx, calls } = load({ props: {}, issues: ISSUES });
  ctx.syncCalendarBlocks({});
  assert.equal(calls.jql.length, 0);
  assert.equal(calls.createdCalendars.length, 0);
  assert.match(calls.logs.join('\n'), /CALENDAR_BLOCKS_ENABLED/);
});

test('syncCalendarBlocks: dry run logs only, creates no calendar or event', () => {
  const { ctx, calls } = load({ props: { CALENDAR_BLOCKS_ENABLED: 'true', ATLASSIAN_DRY_RUN: 'true' }, issues: ISSUES, owned: null });
  ctx.syncCalendarBlocks({});
  assert.equal(calls.createdCalendars.length, 0);
  const log = calls.logs.join('\n');
  assert.match(log, /dry run\): would block ABC-1/);
  assert.match(log, /would block ABC-2/);
});

test('syncCalendarBlocks: dry run on an existing calendar deletes nothing', () => {
  const cal = fakeCalendar('coach-cal');
  const old = fakeEvent(cal, 'Old', at(60), at(120));
  old.setTag('coachPlanStoryKey', 'ABC-9');
  cal.events.push(old);
  const { ctx, calls } = load({ props: { CALENDAR_BLOCKS_ENABLED: 'true', ATLASSIAN_DRY_RUN: 'true' }, issues: ISSUES, owned: cal });
  ctx.syncCalendarBlocks({});
  assert.deepEqual(cal.deleted, []);
  assert.deepEqual(cal.created, []);
  assert.match(calls.logs.join('\n'), /would delete earlier block ABC-9/);
});

test('syncCalendarBlocks: creates the calendar, tags events, leaves own calendar out of free/busy', () => {
  const { ctx, calls, env } = load({ props: { CALENDAR_BLOCKS_ENABLED: 'true' }, issues: ISSUES, owned: null, busy: [{ start: at(0), end: at(30) }] });
  ctx.syncCalendarBlocks({});
  assert.deepEqual(calls.createdCalendars, ['Coach plan']);
  assert.deepEqual(calls.freebusyItems, ['primary']);
  assert.deepEqual(env.owned.created.map((e) => [e.title, e.tags.coachPlanStoryKey, e.start, e.end]), [
    ['Write spec', 'ABC-1', at(30), at(90)],
    ['Fix bug', 'ABC-2', at(90), at(120)],
  ]);
  assert.match(env.owned.created[0].description, /browse\/ABC-1/);
});

test('syncCalendarBlocks: re-run replaces own future blocks, keeps untagged and started ones', () => {
  const props = { CALENDAR_BLOCKS_ENABLED: 'true' };
  const first = load({ props, issues: ISSUES, owned: null });
  first.ctx.syncCalendarBlocks({});
  const cal = first.env.owned;
  const manual = fakeEvent(cal, 'Manual note', at(200), at(230));
  cal.events.push(manual);

  const second = load({ props, issues: ISSUES, owned: cal });
  second.ctx.syncCalendarBlocks({});
  const tagged = cal.events.filter((e) => e.getTag('coachPlanStoryKey'));
  assert.equal(tagged.length, 2, 'no duplicates after a re-run');
  assert.ok(cal.events.includes(manual), 'untagged event kept');
  assert.deepEqual(cal.deleted.sort(), ['Fix bug', 'Write spec']);

  // A third run later in the day keeps the block that already started.
  const third = load({ props, issues: ISSUES, owned: cal, now: at(45) });
  third.ctx.syncCalendarBlocks({});
  const keys = cal.events.filter((e) => e.getTag('coachPlanStoryKey')).map((e) => [e.tags.coachPlanStoryKey, e.start]);
  assert.deepEqual(keys.filter(([k]) => k === 'ABC-1'), [['ABC-1', at(0)]], 'started block kept, not blocked twice');
  assert.equal(keys.filter(([k]) => k === 'ABC-2').length, 1);
});

test('syncCalendarBlocks: Jira failure or a thrown error never throws', () => {
  const a = load({ props: { CALENDAR_BLOCKS_ENABLED: 'true' }, issues: null });
  assert.doesNotThrow(() => a.ctx.syncCalendarBlocks({}));
  assert.match(a.calls.logs.join('\n'), /Jira search failed/);
  const b = load({ props: { CALENDAR_BLOCKS_ENABLED: 'true' }, issues: ISSUES });
  b.ctx.getWorkdayRange = () => { throw new Error('boom'); };
  assert.doesNotThrow(() => b.ctx.syncCalendarBlocks({}));
  assert.match(b.calls.logs.join('\n'), /failed: boom/);
});

test('cbStartedKeys_: tagged events already started today', () => {
  const { ctx } = load();
  const events = [{ tag: 'A', start: at(0) }, { tag: null, start: at(10) }, { tag: 'B', start: at(60) }, { tag: 'C', start: at(-600) }];
  assert.deepEqual(plain(ctx.cbStartedKeys_(events, at(0), at(45))), ['A']);
});
