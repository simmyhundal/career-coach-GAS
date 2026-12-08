/**
 * Goals sync: Jira / Atlassian Goals are the source of truth for monthly OKR counts.
 *
 * Each day, syncGoals():
 *   1. computes every Goals metric from its one source (table GS_METRIC_SOURCES, else Done stories in the KR's Jira epic),
 *   2. writes the values that changed to Goals (setMetricValue in atlassian.js),
 *   3. copies the Goals values into the sheet's Running Count column (table GS_SHEET_KR_TO_METRIC).
 *
 * Runs only when ATLASSIAN_SYNC_ENABLED is "true". With ATLASSIAN_DRY_RUN "true" it logs "would set ..." and writes nothing.
 * previewGoalsSync() always runs as a dry run.
 * Never throws: problems are logged as "Goals sync warning: ..." and the daily run continues.
 * Helpers ending in "_" are pure and covered by tests/goals-sync.test.js.
 */

// Goals metric name -> source. Metric names are stable month to month; KR names are not.
// Any metric not listed here is the count of Done stories under the KR's Jira epic.
const GS_METRIC_SOURCES = {
  'French journal entries': 'frenchJournal',   // Google Doc H1 count (countFrenchJournalEntries)
  'Case interviews': 'soloCaseInterviews',      // Airtable Meetings, sum of Solo_Case_Interview_CM
  'Interview answers': 'interviewAnswers',      // Airtable Responses updated this month
  'Clinicians contacted': 'clinicianContacts',  // Airtable Meetings, sum of Clinician_User_Interview_CM
  'Days with 5+ hrs work': 'manual',            // typed in Goals by hand; never computed
};

// Sheet "Key Results" text -> Goals metric name.
const GS_SHEET_KR_TO_METRIC = {
  '5+ Hours of Work': 'Days with 5+ hrs work',
  'Journal 2+ sentences in French (Mental Health)': 'French journal entries',
  'Complete case interviews solo': 'Case interviews',
  'Prepare PPTs of Experiences': 'Experience PPTs',
  'Develop responses to common interview questions': 'Interview answers',
  "Tell people I'm looking for a PM job": 'People told',
  'Tailor applications to shortlisted companies': 'Tailored applications',
  'Cold outreach to professionals of interest': 'Outreach messages',
  'Document workflow(s) for a process': 'Workflow docs',
  'Quantify market size of a problem': 'Market sizings',
  'Decide on KPI for a problem/solution': 'KPIs decided',
  'Analyse existing solutions of problem': 'Solutions analysed',
  'Write a PRD / one-pager for a feature': 'PRDs',
  'Run a user interview and synthesize insights': 'User interviews',
  'Prioritize a backlog (RICE) for a problem': 'RICE backlogs',
  'Publish results of project / month': 'Results published',
  'Establish contact with active clinicians': 'Clinicians contacted',
  'Publish LinkedIn article on Digital Health': 'Articles published',
};

// Sheet rows that are totals, not key results.
const GS_SHEET_SKIP_OBJECTIVES = ['subtotal', 'total', '% okrs completed'];
// The Goals gateway allows about 10 writes a minute.
const GS_WRITE_SPACING_MS = 6000;

// ---------- Pure helpers ----------

/** Lower-case, single spaces, straight apostrophes. Used for all name matching. */
function gsNormalize_(text) {
  return String(text === null || text === undefined ? '' : text)
    .replace(/[‘’]/g, "'")
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

/** Finds "Jira epic: ABC-12" in a KR description (plain text or an ADF JSON string/object). Returns the key or null. */
function gsParseEpicKey_(description) {
  if (description === null || description === undefined) return null;
  const text = typeof description === 'string' ? description : JSON.stringify(description);
  const m = text.match(/Jira epic:\s*([A-Za-z][A-Za-z0-9_]*-\d+)/i);
  return m ? m[1].toUpperCase() : null;
}

/**
 * JQL for the stories under an epic that moved to Done this month, so a reused epic does not carry counts over.
 * Uses statusCategoryChangedDate, not resolved: some Done stories have no resolution date set.
 * startOfMonth() is in the Jira user's time zone.
 */
function gsEpicDoneJql_(epicKey) {
  return 'parent = ' + epicKey + ' AND statusCategory = Done AND statusCategoryChangedDate >= startOfMonth()';
}

/**
 * Where a metric's value comes from:
 *   {type:'manual'} | {type:'counter', counter} | {type:'epic', epicKey} | {type:'none'}
 * The table wins over the epic line.
 */
function gsResolveSource_(metricName, description, sources) {
  const table = sources || GS_METRIC_SOURCES;
  const wanted = gsNormalize_(metricName);
  const hit = Object.keys(table).find((k) => gsNormalize_(k) === wanted);
  if (hit) {
    return table[hit] === 'manual' ? { type: 'manual' } : { type: 'counter', counter: table[hit] };
  }
  const epicKey = gsParseEpicKey_(description);
  return epicKey ? { type: 'epic', epicKey: epicKey } : { type: 'none' };
}

/** Flattens key results into one row per metric: [{krName, description, metricId, metricName, currentValue}]. */
function gsListMetrics_(keyResults) {
  const out = [];
  (keyResults || []).forEach((kr) => {
    (kr.metricTargets || []).forEach((m) => {
      out.push({
        krName: kr.name,
        description: kr.description || '',
        metricId: m.metricId,
        metricName: m.metricName,
        currentValue: m.currentValue,
      });
    });
  });
  return out;
}

/** "" / null / non-numbers -> null; otherwise a number. */
function gsToNumber_(value) {
  if (value === null || value === undefined || value === '') return null;
  const n = Number(value);
  return isFinite(n) ? n : null;
}

/** True when computed is a number and differs from current (a missing current counts as different). */
function gsValueChanged_(current, computed) {
  const c = gsToNumber_(computed);
  if (c === null) return false;
  const cur = gsToNumber_(current);
  return cur === null || cur !== c;
}

/**
 * Compares Goals metrics with computed values.
 * computed: {metricName: number|null|undefined}; null/undefined = no value, never written.
 * Returns [{metricName, metricId, from, to}] for changed metrics only.
 */
function gsPlanGoalsWrites_(metrics, computed) {
  return (metrics || [])
    .filter((m) => Object.prototype.hasOwnProperty.call(computed, m.metricName))
    .filter((m) => gsValueChanged_(m.currentValue, computed[m.metricName]))
    .map((m) => ({
      metricName: m.metricName,
      metricId: m.metricId,
      from: gsToNumber_(m.currentValue),
      to: gsToNumber_(computed[m.metricName]),
    }));
}

/** True for sheet rows that are blank, totals, or have a number in the Key Results column. */
function gsIsSkippableRow_(objective, krText) {
  const kr = String(krText === null || krText === undefined ? '' : krText).trim();
  if (!kr) return true;
  if (/^-?\d+(\.\d+)?%?$/.test(kr)) return true;
  return GS_SHEET_SKIP_OBJECTIVES.indexOf(gsNormalize_(objective)) !== -1;
}

/**
 * Plans the Running Count copy.
 * rows: sheet values (row 0 = headers with "Objective", "Key Results", "Running Count").
 * goalsValues: {metricName: number|null}, the values Goals holds after today's writes.
 * Returns {updates:[{rowNumber, kr, metricName, from, to}], warnings:[string]}. rowNumber is 1-based.
 */
function gsPlanSheetCopy_(rows, goalsValues, krToMetric) {
  const table = krToMetric || GS_SHEET_KR_TO_METRIC;
  const result = { updates: [], warnings: [] };
  if (!rows || !rows.length) {
    result.warnings.push('the month tab is empty.');
    return result;
  }
  const headers = rows[0].map((h) => String(h).trim());
  const idxObj = headers.indexOf('Objective');
  const idxKR = headers.indexOf('Key Results');
  const idxRun = headers.indexOf('Running Count');
  if (idxKR === -1 || idxRun === -1) {
    result.warnings.push("could not find 'Key Results' or 'Running Count' columns in the month tab.");
    return result;
  }
  const byKr = {};
  Object.keys(table).forEach((k) => { byKr[gsNormalize_(k)] = table[k]; });
  const valueByMetric = {};
  Object.keys(goalsValues || {}).forEach((k) => { valueByMetric[gsNormalize_(k)] = goalsValues[k]; });

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i] || [];
    const krText = row[idxKR];
    if (gsIsSkippableRow_(idxObj === -1 ? '' : row[idxObj], krText)) continue;
    const kr = String(krText).trim();
    const metricName = byKr[gsNormalize_(kr)];
    if (!metricName) {
      result.warnings.push('sheet KR "' + kr + '" has no Goals metric mapping.');
      continue;
    }
    if (!Object.prototype.hasOwnProperty.call(valueByMetric, gsNormalize_(metricName))) {
      result.warnings.push('Goals metric "' + metricName + '" (sheet KR "' + kr + '") is not in this month\'s key results.');
      continue;
    }
    const to = gsToNumber_(valueByMetric[gsNormalize_(metricName)]);
    if (to === null) continue; // Goals has no value yet: leave the sheet alone
    if (gsValueChanged_(row[idxRun], to)) {
      result.updates.push({ rowNumber: i + 1, kr: kr, metricName: metricName, from: gsToNumber_(row[idxRun]), to: to });
    }
  }
  return result;
}

// ---------- GAS-bound functions ----------

// Warnings from this execution, so runWeeklyDigest() can show them. Logging is unchanged.
const gsWarnings_ = [];

function gsWarn_(message) {
  Logger.log('Goals sync warning: ' + message);
  gsWarnings_.push(String(message));
}

/** Copies of the "Goals sync warning: ..." messages logged so far in this execution. */
function getGoalsSyncWarnings() {
  return gsWarnings_.slice();
}

/** Lazily computes the table-sourced counters. Each returns a number or null (warned). Reads each Airtable table at most once. */
function gsMakeCounters_() {
  const cache = {};
  const props = () => PropertiesService.getScriptProperties();
  const airtable = (baseKey, tableKey, tableDefault) => {
    const id = baseKey + '/' + tableKey;
    if (Object.prototype.hasOwnProperty.call(cache, id)) return cache[id];
    const p = props();
    const pat = p.getProperty('AIRTABLE_PAT');
    const baseId = p.getProperty(baseKey);
    const table = p.getProperty(tableKey) || tableDefault;
    if (!pat || !baseId) {
      gsWarn_('missing AIRTABLE_PAT or ' + baseKey + '; cannot read ' + table + '.');
      cache[id] = null;
      return null;
    }
    try {
      cache[id] = fetchAirtableRecords(baseId, table, pat);
    } catch (e) {
      gsWarn_('Airtable read of ' + table + ' failed: ' + (e && e.message ? e.message : e));
      cache[id] = null;
    }
    return cache[id];
  };
  const meetings = () => airtable('AIRTABLE_BASE_ID_CRM', 'AIRTABLE_TABLE_NAME_MEETINGS', 'Meetings');
  return {
    frenchJournal: () => countFrenchJournalEntries(),
    soloCaseInterviews: () => { const r = meetings(); return r ? sumAirtableField(r, 'Solo_Case_Interview_CM') : null; },
    clinicianContacts: () => { const r = meetings(); return r ? sumAirtableField(r, 'Clinician_User_Interview_CM') : null; },
    interviewAnswers: () => {
      const r = airtable('AIRTABLE_BASE_ID', 'AIRTABLE_TABLE_NAME', 'Responses');
      return r ? countResponsesUpdatedThisMonth(r) : null;
    },
  };
}

/** Computes {metricName: number|null} for the metrics that have a source. Manual and unsourced metrics are left out. */
function gsComputeValues_(metrics, counters) {
  const computed = {};
  metrics.forEach((m) => {
    const source = gsResolveSource_(m.metricName, m.description);
    if (source.type === 'manual') return;
    if (source.type === 'none') {
      gsWarn_('metric "' + m.metricName + '" (' + m.krName + ') has no source and no "Jira epic:" line.');
      return;
    }
    let value = null;
    try {
      if (source.type === 'counter') {
        const fn = counters[source.counter];
        value = fn ? fn() : null;
        if (value === null || value === undefined) gsWarn_('could not compute "' + m.metricName + '" from ' + source.counter + '.');
      } else {
        const issues = jiraSearch(gsEpicDoneJql_(source.epicKey), ['status']);
        if (issues === null) {
          gsWarn_('epic ' + source.epicKey + ' for "' + m.metricName + '" not found, or the Jira search failed.');
        } else {
          value = issues.length;
        }
      }
    } catch (e) {
      gsWarn_('computing "' + m.metricName + '" failed: ' + (e && e.message ? e.message : e));
      value = null;
    }
    computed[m.metricName] = gsToNumber_(value);
  });
  return computed;
}

/**
 * Daily entry point, called from runDailyCoach(). sheet = this month's OKR tab.
 * options.forceDryRun: log only, even if writes are enabled (used by previewGoalsSync).
 */
function syncGoals(sheet, options) {
  try {
    const config = atlGetConfig_();
    if (!config) return;
    const forceDryRun = !!(options && options.forceDryRun);
    if (!config.syncEnabled && !forceDryRun) {
      Logger.log('Goals sync: ATLASSIAN_SYNC_ENABLED is not true. Skipping.');
      return;
    }
    const dryRun = forceDryRun || config.dryRun;
    const tag = dryRun ? 'Goals sync (dry run): ' : 'Goals sync: ';

    // 1. Read this month's key results and compute each metric.
    const keyResults = getMonthKeyResults(new Date());
    if (keyResults === null) {
      gsWarn_('could not read this month\'s key results. Skipping.');
      return;
    }
    if (!keyResults.length) {
      gsWarn_('no key results for this month yet. Skipping.');
      return;
    }
    const metrics = gsListMetrics_(keyResults);
    const computed = gsComputeValues_(metrics, gsMakeCounters_());

    // 2. Write changed values to Goals. goalsValues = what Goals holds afterwards.
    const goalsValues = {};
    metrics.forEach((m) => { goalsValues[m.metricName] = gsToNumber_(m.currentValue); });
    const writes = gsPlanGoalsWrites_(metrics, computed);
    let written = 0;
    writes.forEach((w) => {
      if (dryRun) {
        Logger.log(tag + 'would set Goals "' + w.metricName + '" from ' + w.from + ' to ' + w.to + '.');
        goalsValues[w.metricName] = w.to;
        return;
      }
      if (written > 0) Utilities.sleep(GS_WRITE_SPACING_MS);
      written++;
      const res = setMetricValue(w.metricId, w.to);
      if (res && res.ok) {
        Logger.log(tag + 'set Goals "' + w.metricName + '" from ' + w.from + ' to ' + w.to + '.');
        goalsValues[w.metricName] = w.to;
      } else {
        gsWarn_('write of "' + w.metricName + '" (' + w.from + ' -> ' + w.to + ') failed; the sheet keeps the Goals value.');
      }
    });
    Logger.log(tag + writes.length + ' Goals change(s) of ' + metrics.length + ' metric(s).');

    // 3. Copy Goals values into the sheet's Running Count.
    if (!sheet) {
      gsWarn_('no OKR sheet tab; skipping the copy to the sheet.');
      return;
    }
    const rows = sheet.getDataRange().getValues();
    const plan = gsPlanSheetCopy_(rows, goalsValues);
    plan.warnings.forEach(gsWarn_);
    const idxRun = rows[0].map((h) => String(h).trim()).indexOf('Running Count');
    plan.updates.forEach((u) => {
      if (dryRun) {
        Logger.log(tag + 'would set sheet row ' + u.rowNumber + ' "' + u.kr + '" from ' + u.from + ' to ' + u.to + '.');
        return;
      }
      try {
        sheet.getRange(u.rowNumber, idxRun + 1).setValue(u.to);
        Logger.log(tag + 'set sheet row ' + u.rowNumber + ' "' + u.kr + '" from ' + u.from + ' to ' + u.to + '.');
      } catch (e) {
        gsWarn_('sheet write for "' + u.kr + '" failed: ' + (e && e.message ? e.message : e));
      }
    });
    Logger.log(tag + plan.updates.length + ' sheet change(s).');
  } catch (e) {
    gsWarn_('unexpected error: ' + (e && e.message ? e.message : e));
  }
}

/** Read-only: logs what syncGoals would change today. Run from the GAS editor. */
function previewGoalsSync() {
  let sheet = null;
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const configSheet = ss.getSheetByName('Sheet2');
    const config = {};
    if (configSheet) configSheet.getRange('B2:C10').getValues().forEach((r) => { config[r[0]] = r[1]; });
    sheet = config.OKR_SHEET_ID ? getCurrentOKRSheet(config) : null;
  } catch (e) {
    gsWarn_('could not open the OKR sheet: ' + (e && e.message ? e.message : e));
  }
  syncGoals(sheet, { forceDryRun: true });
}
