/**
 * Atlassian client: Jira REST + Atlassian Goals GraphQL.
 *
 * All settings come from Script Properties (this repo is public):
 *   ATLASSIAN_SITE, ATLASSIAN_EMAIL, ATLASSIAN_API_TOKEN, ATLASSIAN_CLOUD_ID  (required)
 *   JIRA_PROJECT_KEY       (default KAN)
 *   ATLASSIAN_SYNC_ENABLED (default false)
 *   ATLASSIAN_DRY_RUN      (default false; only matters once sync is enabled)
 *
 * Writes happen only when ATLASSIAN_SYNC_ENABLED is "true" and ATLASSIAN_DRY_RUN is not "true".
 * Public functions never throw: they log and return null so the sheet flow keeps working.
 * Helpers ending in "_" are pure and covered by tests/atlassian.test.js.
 */

const ATL_REQUIRED_KEYS = ['ATLASSIAN_SITE', 'ATLASSIAN_EMAIL', 'ATLASSIAN_API_TOKEN', 'ATLASSIAN_CLOUD_ID'];
const ATL_MAX_TRIES = 3;
const ATL_MAX_SLEEP_MS = 30000;
const ATL_MAX_PAGES = 20;
const ATL_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const ATL_KR_SEPARATOR = ' · ';

const ATL_MONTH_KRS_QUERY =
  'query MonthKeyResults($containerId: ID!, $searchString: String, $after: String) { ' +
  'goals_search(containerId: $containerId, searchString: $searchString, first: 50, after: $after) { ' +
  'pageInfo { hasNextPage endCursor } ' +
  'edges { node { id key name isArchived description ' +
  'metricTargets(first: 10) { edges { node { id startValue targetValue snapshotValue { value } metric { id name type } } } } ' +
  '} } } }';

const ATL_SET_METRIC_VALUE_MUTATION =
  'mutation SetMetricValue($input: TownsquareGoalsCreateMetricValueInput!) { ' +
  'goals_createMetricValue(input: $input) { success errors { message } metricValue { id } } }';

// ---------- Pure helpers ----------

/** Reads settings from a plain {key: value} object. Returns {ok, missing, config}. */
function atlParseConfig_(props) {
  const get = (k) => {
    const v = props && props[k];
    return v === undefined || v === null ? '' : String(v).trim();
  };
  const missing = ATL_REQUIRED_KEYS.filter((k) => !get(k));
  const syncEnabled = get('ATLASSIAN_SYNC_ENABLED').toLowerCase() === 'true';
  const dryRunFlag = get('ATLASSIAN_DRY_RUN').toLowerCase() === 'true';
  return {
    ok: missing.length === 0,
    missing: missing,
    config: {
      site: atlNormalizeSite_(get('ATLASSIAN_SITE')),
      email: get('ATLASSIAN_EMAIL'),
      token: get('ATLASSIAN_API_TOKEN'),
      cloudId: get('ATLASSIAN_CLOUD_ID'),
      projectKey: get('JIRA_PROJECT_KEY') || 'KAN',
      syncEnabled: syncEnabled,
      dryRun: !syncEnabled || dryRunFlag,
    },
  };
}

/** "https://x.atlassian.net/" -> "x.atlassian.net" */
function atlNormalizeSite_(site) {
  return String(site || '').trim().replace(/^https?:\/\//i, '').replace(/\/+$/, '');
}

function atlGoalsContainerId_(cloudId) {
  return 'ari:cloud:townsquare::site/' + cloudId;
}

function atlBuildJiraSearchUrl_(site, jql, fields, nextPageToken, maxResults) {
  const params = ['jql=' + encodeURIComponent(jql)];
  if (fields && fields.length) params.push('fields=' + encodeURIComponent(fields.join(',')));
  params.push('maxResults=' + (maxResults || 100));
  if (nextPageToken) params.push('nextPageToken=' + encodeURIComponent(nextPageToken));
  return 'https://' + site + '/rest/api/3/search/jql?' + params.join('&');
}

/**
 * Decides whether to retry. Only 429 is retried, up to ATL_MAX_TRIES attempts in all.
 * attempt is 1-based (1 = the call that just failed). Returns ms to wait, or -1 for no retry.
 */
function atlRetryDelayMs_(status, headers, attempt) {
  if (status !== 429 || attempt >= ATL_MAX_TRIES) return -1;
  let retryAfter = null;
  Object.keys(headers || {}).forEach((k) => {
    if (k.toLowerCase() === 'retry-after') retryAfter = headers[k];
  });
  const seconds = Number(retryAfter);
  const ms = retryAfter !== null && isFinite(seconds) && seconds >= 0
    ? seconds * 1000
    : Math.pow(2, attempt) * 1000;
  return Math.min(ms, ATL_MAX_SLEEP_MS);
}

/** "2026-12" -> "Dec 26 · " */
function atlMonthPrefix_(yearMonth) {
  const parts = String(yearMonth).split('-');
  const month = ATL_MONTHS[Number(parts[1]) - 1];
  if (!month || parts[0].length !== 4) return null;
  return month + ' ' + parts[0].slice(2) + ATL_KR_SEPARATOR;
}

/** Keeps non-archived goals whose name starts with the month prefix and maps them to the client shape. */
function atlMapMonthKeyResults_(nodes, prefix) {
  return (nodes || [])
    .filter((n) => n && !n.isArchived && typeof n.name === 'string' && n.name.indexOf(prefix) === 0)
    .map((n) => ({
      goalId: n.id,
      key: n.key,
      name: n.name,
      description: n.description || '',
      metricTargets: ((n.metricTargets && n.metricTargets.edges) || []).map((e) => {
        const t = e.node || {};
        const metric = t.metric || {};
        return {
          metricTargetId: t.id,
          metricId: metric.id,
          metricName: metric.name,
          metricType: metric.type,
          startValue: t.startValue,
          targetValue: t.targetValue,
          currentValue: t.snapshotValue && t.snapshotValue.value !== undefined ? t.snapshotValue.value : null,
        };
      }),
    }));
}

// ---------- GAS-bound functions ----------

/** Returns the parsed config, or null (logged) if a required key is missing. */
function atlGetConfig_() {
  const parsed = atlParseConfig_(PropertiesService.getScriptProperties().getProperties());
  if (!parsed.ok) {
    Logger.log('Atlassian: missing Script Properties: ' + parsed.missing.join(', ') + '. Skipping.');
    return null;
  }
  return parsed.config;
}

function atlAuthHeader_(config) {
  return 'Basic ' + Utilities.base64Encode(config.email + ':' + config.token);
}

/** UrlFetchApp.fetch with 429 backoff. Returns {status, body} or null on a network error. */
function atlFetchWithRetry_(url, options) {
  const opts = Object.assign({ muteHttpExceptions: true }, options);
  for (let attempt = 1; attempt <= ATL_MAX_TRIES; attempt++) {
    let response;
    try {
      response = UrlFetchApp.fetch(url, opts);
    } catch (e) {
      Logger.log('Atlassian: request failed: ' + (e && e.message ? e.message : e));
      return null;
    }
    const status = response.getResponseCode();
    const delay = atlRetryDelayMs_(status, response.getHeaders(), attempt);
    if (delay < 0) return { status: status, body: response.getContentText() };
    Logger.log('Atlassian: 429, retrying in ' + delay + ' ms (attempt ' + attempt + ').');
    Utilities.sleep(delay);
  }
  return null; // unreachable: the last attempt always returns above
}

function atlParseJson_(text) {
  try {
    return JSON.parse(text);
  } catch (e) {
    return null;
  }
}

/**
 * POSTs a named GraphQL operation to the Atlassian gateway.
 * Returns {status, data, errors} (errors may come with 200 and partial data), or null on missing config / network error.
 */
function atlassianGraphQL(operationName, query, variables) {
  if (!operationName) {
    Logger.log('Atlassian: GraphQL operationName is required (the gateway rejects unnamed operations).');
    return null;
  }
  const config = atlGetConfig_();
  if (!config) return null;
  const res = atlFetchWithRetry_('https://' + config.site + '/gateway/api/graphql', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: atlAuthHeader_(config), Accept: 'application/json' },
    payload: JSON.stringify({ operationName: operationName, query: query, variables: variables || {} }),
  });
  if (!res) return null;
  const body = atlParseJson_(res.body) || {};
  const errors = body.errors || (res.status >= 400 ? [{ message: 'HTTP ' + res.status }] : null);
  if (errors) Logger.log('Atlassian: GraphQL ' + operationName + ' errors: ' + JSON.stringify(errors).slice(0, 500));
  return { status: res.status, data: body.data || null, errors: errors };
}

/** Runs a JQL search over all pages. Returns an array of issues, or null on failure. */
function jiraSearch(jql, fields) {
  const config = atlGetConfig_();
  if (!config) return null;
  const issues = [];
  let token = null;
  for (let page = 0; page < ATL_MAX_PAGES; page++) {
    const res = atlFetchWithRetry_(atlBuildJiraSearchUrl_(config.site, jql, fields, token), {
      method: 'get',
      headers: { Authorization: atlAuthHeader_(config), Accept: 'application/json' },
    });
    if (!res) return null;
    if (res.status !== 200) {
      Logger.log('Atlassian: Jira search HTTP ' + res.status + ': ' + String(res.body).slice(0, 300));
      return null;
    }
    const body = atlParseJson_(res.body) || {};
    (body.issues || []).forEach((i) => issues.push(i));
    token = body.nextPageToken;
    if (!token || body.isLast) return issues;
  }
  Logger.log('Atlassian: Jira search stopped at ' + ATL_MAX_PAGES + ' pages.');
  return issues;
}

/**
 * This month's key results ("<Mon> <YY> · ...") with their metric targets:
 * [{goalId, key, name, description, metricTargets:[{metricTargetId, metricId, metricName, metricType, startValue, targetValue, currentValue}]}]
 * Month is taken in the script time zone. Returns null on failure.
 */
function getMonthKeyResults(date) {
  const config = atlGetConfig_();
  if (!config) return null;
  const prefix = atlMonthPrefix_(Utilities.formatDate(date || new Date(), Session.getScriptTimeZone(), 'yyyy-MM'));
  const nodes = [];
  let after = null;
  for (let page = 0; page < ATL_MAX_PAGES; page++) {
    const res = atlassianGraphQL('MonthKeyResults', ATL_MONTH_KRS_QUERY, {
      containerId: atlGoalsContainerId_(config.cloudId),
      searchString: prefix.replace(ATL_KR_SEPARATOR, ''),
      after: after,
    });
    const conn = res && res.data && res.data.goals_search;
    if (!conn) return null;
    (conn.edges || []).forEach((e) => nodes.push(e.node));
    if (!conn.pageInfo || !conn.pageInfo.hasNextPage) break;
    after = conn.pageInfo.endCursor;
  }
  return atlMapMonthKeyResults_(nodes, prefix);
}

/**
 * Records a new value on a Goals metric. Does nothing unless sync is enabled and dry run is off.
 * Returns {dryRun:true}, {ok:true, metricValueId}, or null on failure.
 */
function setMetricValue(metricId, value) {
  const config = atlGetConfig_();
  if (!config) return null;
  const num = Number(value);
  if (!metricId || value === null || value === '' || !isFinite(num)) {
    Logger.log('Atlassian: setMetricValue needs a metricId and a number.');
    return null;
  }
  if (config.dryRun) {
    Logger.log('Atlassian (dry run): would set metric ' + metricId + ' to ' + num + '.');
    return { dryRun: true };
  }
  const res = atlassianGraphQL('SetMetricValue', ATL_SET_METRIC_VALUE_MUTATION, {
    input: { metricId: metricId, value: num },
  });
  const payload = res && res.data && res.data.goals_createMetricValue;
  if (!payload || !payload.success) {
    const msgs = ((payload && payload.errors) || (res && res.errors) || []).map((e) => e.message).join('; ');
    Logger.log('Atlassian: setMetricValue failed: ' + (msgs || 'no response'));
    return null;
  }
  return { ok: true, metricValueId: payload.metricValue ? payload.metricValue.id : null };
}

/** Read-only: logs this month's key results, their metrics, and the Jira project size. Run from the GAS editor. */
function previewAtlassian() {
  const config = atlGetConfig_();
  if (!config) return;
  Logger.log('Atlassian: sync ' + (config.syncEnabled ? 'enabled' : 'disabled') +
    ', dry run ' + (config.dryRun ? 'on' : 'off') + ', Jira project ' + config.projectKey + '.');

  const krs = getMonthKeyResults(new Date());
  if (!krs) {
    Logger.log('Atlassian: could not read key results.');
  } else {
    Logger.log('Atlassian: ' + krs.length + ' key results this month.');
    krs.forEach((kr) => {
      Logger.log(kr.key + '  ' + kr.name);
      kr.metricTargets.forEach((m) => {
        Logger.log('    ' + m.metricName + ' (' + m.metricType + '): ' + m.currentValue +
          ' / ' + m.targetValue + ' (start ' + m.startValue + ')');
      });
    });
  }

  const issues = jiraSearch('project = "' + config.projectKey + '" AND statusCategory != Done', ['summary', 'status']);
  Logger.log(issues ? 'Jira: ' + issues.length + ' open issues in ' + config.projectKey + '.' : 'Jira: search failed.');
}
