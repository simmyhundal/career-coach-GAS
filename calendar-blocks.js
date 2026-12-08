/**
 * Calendar blocks: puts today's open Jira sprint stories into the calendar as time blocks (#37).
 *
 * Script Properties (this repo is public, so nothing site-specific lives here):
 *   CALENDAR_BLOCKS_ENABLED (default false): nothing runs unless this is "true".
 *   ATLASSIAN_DRY_RUN       (default false): when "true", log the planned blocks and touch no calendar.
 *   The Atlassian keys from atlassian.js (site, email, token, cloud id, JIRA_PROJECT_KEY).
 *
 * Safety:
 *   - Only the owned calendar named "Coach plan" is ever written to (created if missing).
 *   - Only events this script tagged (tag CB_TAG = story key) are ever deleted, and only those
 *     that start later today, so a re-run replaces the rest of today's plan without duplicates.
 *   - Never throws: errors are logged so the rest of runDailyCoach keeps going.
 * Helpers ending in "_" are pure and covered by tests/calendar-blocks.test.js.
 */

const CB_CALENDAR_NAME = 'Coach plan';
const CB_TAG = 'coachPlanStoryKey';
const CB_MAX_STORIES = 3;
const CB_DEFAULT_MINUTES = 60;
const CB_MIN_SLOT_MINUTES = 15;
const CB_MINUTE_MS = 60 * 1000;

// ---------- Pure helpers ----------

/** Reads the calendar-block flags from a plain {key: value} object. */
function cbParseFlags_(props) {
  const get = (k) => String((props && props[k]) || '').trim().toLowerCase();
  return {
    enabled: get('CALENDAR_BLOCKS_ENABLED') === 'true',
    dryRun: get('ATLASSIAN_DRY_RUN') === 'true',
  };
}

/** JQL for open stories in the active sprint, best-ranked first. */
function cbSprintJql_(projectKey) {
  return 'project = "' + projectKey + '" AND sprint in openSprints() AND statusCategory != Done ' +
    'AND issuetype not in subTaskIssueTypes() ORDER BY Rank ASC';
}

/**
 * Free gaps between busy intervals inside [dayStart, dayEnd], never before `now`.
 * All times are epoch ms. busy: [{start, end}] (ms, Date or ISO string). Returns [{start, end}] in ms,
 * dropping gaps shorter than CB_MIN_SLOT_MINUTES.
 */
function cbFreeSlots_(busy, dayStart, dayEnd, now) {
  const toMs = (v) => (typeof v === 'number' ? v : new Date(v).getTime());
  let cursor = Math.max(toMs(dayStart), now === undefined ? -Infinity : toMs(now));
  const end = toMs(dayEnd);
  const sorted = (busy || [])
    .map((b) => ({ start: toMs(b.start), end: toMs(b.end) }))
    .filter((b) => b.end > b.start)
    .sort((a, b) => a.start - b.start);
  const slots = [];
  const push = (s, e) => {
    if (e - s >= CB_MIN_SLOT_MINUTES * CB_MINUTE_MS) slots.push({ start: s, end: e });
  };
  sorted.forEach((b) => {
    if (b.start > cursor) push(cursor, Math.min(b.start, end));
    if (b.end > cursor) cursor = b.end;
  });
  if (end > cursor) push(cursor, end);
  return slots;
}

/** Jira issues -> [{key, summary, minutes}] in the given (rank) order. Estimate is seconds; default 60 min. */
function cbSelectStories_(issues) {
  return (issues || []).map((i) => {
    const f = i.fields || {};
    const secs = Number(f.timeoriginalestimate);
    const minutes = secs > 0 ? Math.round(secs / 60) : CB_DEFAULT_MINUTES;
    return {
      key: i.key,
      summary: String(f.summary || i.key).trim(),
      minutes: minutes,
      estimated: secs > 0,
    };
  });
}

/**
 * Greedy fill: in rank order, each story goes at the start of the earliest slot with enough room left.
 * A story that fits nowhere is skipped (listed in `skipped`); a later, shorter story can still be placed.
 * Stops after maxStories placements. Returns {blocks: [{key, summary, minutes, start, end}], skipped: [story]}.
 */
function cbFillSlots_(slots, stories, maxStories) {
  const cap = maxStories === undefined ? CB_MAX_STORIES : maxStories;
  const free = (slots || []).map((s) => ({ start: s.start, end: s.end }));
  const blocks = [];
  const skipped = [];
  (stories || []).forEach((story) => {
    if (blocks.length >= cap) return;
    const need = story.minutes * CB_MINUTE_MS;
    const slot = free.find((s) => s.end - s.start >= need);
    if (!slot) {
      skipped.push(story);
      return;
    }
    blocks.push({ key: story.key, summary: story.summary, minutes: story.minutes, start: slot.start, end: slot.start + need });
    slot.start += need;
  });
  return { blocks: blocks, skipped: skipped };
}

/**
 * Which existing events to delete before re-planning: only events carrying our tag,
 * starting in [from, dayEnd). events: [{tag, start}] (start in ms). Returns the matching entries.
 */
function cbEventsToReplace_(events, from, dayEnd) {
  return (events || []).filter((e) => !!e.tag && e.start >= from && e.start < dayEnd);
}

/** Story keys of our tagged events that started today before `from` (kept, so not blocked again). */
function cbStartedKeys_(events, dayStart, from) {
  return (events || []).filter((e) => !!e.tag && e.start >= dayStart && e.start < from).map((e) => e.tag);
}

function cbEventDescription_(site, block) {
  const lines = [];
  if (site) lines.push('https://' + site + '/browse/' + block.key);
  lines.push('Estimate: ' + block.minutes + ' min');
  lines.push('[coach-plan ' + block.key + ']');
  return lines.join('\n');
}

// ---------- GAS-bound functions ----------

/**
 * Plans today's blocks and, unless dry run, writes them to the "Coach plan" calendar.
 * options.forceDryRun logs only; options.ignoreEnabled runs even when CALENDAR_BLOCKS_ENABLED is off.
 * Never throws.
 */
function syncCalendarBlocks(config, options) {
  const opts = options || {};
  try {
    const flags = cbParseFlags_(PropertiesService.getScriptProperties().getProperties());
    if (!flags.enabled && !opts.ignoreEnabled) {
      Logger.log('Calendar blocks: CALENDAR_BLOCKS_ENABLED is not "true". Skipping.');
      return;
    }
    const dryRun = flags.dryRun || !!opts.forceDryRun;
    const tag = dryRun ? 'Calendar blocks (dry run): ' : 'Calendar blocks: ';

    const atl = atlGetConfig_();
    if (!atl) return;
    const issues = jiraSearch(cbSprintJql_(atl.projectKey), ['summary', 'timeoriginalestimate']);
    if (!issues) {
      Logger.log(tag + 'Jira search failed. Skipping.');
      return;
    }
    const stories = cbSelectStories_(issues);

    const workday = getWorkdayRange(config);
    const now = Date.now();
    const dayStart = workday.start.getTime();
    const dayEnd = workday.end.getTime();
    if (Math.max(now, dayStart) >= dayEnd) {
      Logger.log(tag + 'workday is over. Skipping.');
      return;
    }

    // Remove our own not-yet-started blocks first, so they don't count as busy; keep ones already started
    // and don't block those stories again today.
    const from = Math.max(now, dayStart);
    const calendar = dryRun ? cbFindCalendar_() : cbGetOrCreateCalendar_();
    let alreadyBlocked = [];
    if (calendar) {
      const existing = calendar.getEvents(new Date(dayStart), new Date(dayEnd)).map((ev) => ({
        ev: ev, tag: ev.getTag(CB_TAG), start: ev.getStartTime().getTime(),
      }));
      alreadyBlocked = cbStartedKeys_(existing, dayStart, from);
      cbEventsToReplace_(existing, from, dayEnd).forEach((e) => {
        if (dryRun) {
          Logger.log(tag + 'would delete earlier block ' + e.tag + ' at ' + new Date(e.start));
        } else {
          e.ev.deleteEvent();
        }
      });
    }
    const todo = stories.filter((s) => alreadyBlocked.indexOf(s.key) === -1);

    const busy = cbBusyIntervals_(dayStart, dayEnd, calendar ? calendar.getId() : null);
    if (!busy) return;
    const plan = cbFillSlots_(cbFreeSlots_(busy, dayStart, dayEnd, now), todo, CB_MAX_STORIES - alreadyBlocked.length);

    plan.blocks.forEach((b) => {
      const label = b.key + ' "' + b.summary + '" ' + b.minutes + ' min at ' + formatEventTimeRange(new Date(b.start), new Date(b.end));
      if (dryRun) {
        Logger.log(tag + 'would block ' + label);
        return;
      }
      const ev = calendar.createEvent(b.summary, new Date(b.start), new Date(b.end), {
        description: cbEventDescription_(atl.site, b),
      });
      ev.setTag(CB_TAG, b.key);
      Logger.log(tag + 'blocked ' + label);
    });
    plan.skipped.forEach((s) => Logger.log(tag + 'no free slot for ' + s.key + ' (' + s.minutes + ' min).'));
    if (!plan.blocks.length) Logger.log(tag + 'nothing to block today.');
  } catch (e) {
    Logger.log('Calendar blocks: failed: ' + (e && e.message ? e.message : e));
  }
}

/** Busy intervals across the CalendarIds sheet (same Freebusy query as getDailyAvailability), minus our own calendar. */
function cbBusyIntervals_(dayStart, dayEnd, ownCalendarId) {
  const ids = getCalendarIds().filter((id) => id !== ownCalendarId);
  const response = Calendar.Freebusy.query({
    timeMin: new Date(dayStart).toISOString(),
    timeMax: new Date(dayEnd).toISOString(),
    items: ids.map((id) => ({ id: id })),
  });
  let busy = [];
  for (const id in response.calendars) {
    const cal = response.calendars[id];
    if (cal.errors && cal.errors.length) {
      Logger.log('Calendar blocks: free/busy error for a calendar; not blocking today to be safe.');
      return null;
    }
    busy = busy.concat(cal.busy || []);
  }
  return busy;
}

function cbFindCalendar_() {
  const owned = CalendarApp.getOwnedCalendarsByName(CB_CALENDAR_NAME);
  return owned.length ? owned[0] : null;
}

function cbGetOrCreateCalendar_() {
  return cbFindCalendar_() || CalendarApp.createCalendar(CB_CALENDAR_NAME);
}

/** Logs what today's run would block. Writes nothing. */
function previewCalendarBlocks() {
  const configData = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet2').getRange('B2:C10').getValues();
  const config = {};
  configData.forEach((row) => { config[row[0]] = row[1]; });
  syncCalendarBlocks(config, { forceDryRun: true, ignoreEnabled: true });
}
