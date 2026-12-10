/**
 * ══════════════════════════════════════════════════════════════
 *  NFC / QR Time Clock System — Google Apps Script backend
 *
 *  Paired frontend: index.html (GitHub Pages)
 *
 *  【First-time setup】
 *   1. Put the spreadsheet ID into CONFIG.SHEET_ID
 *   2. Run setup() once from the editor
 *   3. Deploy as a web app
 *        Execute as: Me
 *        Who has access: Anyone
 *   4. Paste the issued /exec URL into CONFIG.API_URL in index.html
 *   5. Enter each date's scheduled hours (start time + hours) into the
 *      schedules sheet by hand — or use schedule.html (see below) to add
 *      many dates at once. employee_code and practice_loc_id are both
 *      optional — leave employee_code blank for "everyone" and
 *      practice_loc_id blank for "any location". This lets different staff
 *      working at the same location have different hours, and the same
 *      employee have different hours depending on which location they
 *      check in at. The most specific row (employee + location) wins.
 *   6. Register practice locations in the locations sheet (type is
 *      either FIXED or PORTABLE)
 *      → The "Practice Location" buttons on the punch screen are built
 *        from this automatically. FIXED locations are GPS-checked;
 *        PORTABLE locations are not (only the address is recorded).
 *   7. Run installWeeklyTrigger() once
 *      → Every Monday at 3am, last week's (Mon–Sun) worked hours per
 *        employee are automatically summarized into weekly_summary
 *   8. Set a password in setReportPassword() and run it once
 *      → This password gates report.html AND schedule.html, the two
 *        admin-only pages (see below).
 *
 *  【Only 2 links are distributed to staff】
 *   Fixed locations : index.html?l=FIXED     (one shared link for all fixed sites)
 *   Portable        : index.html?l=PORTABLE
 *   l is not a specific location ID — it's one of these two mode names.
 *   Either link then lets staff pick the actual place from the
 *   "Practice Location" buttons, sourced from locations rows matching
 *   that type.
 *
 *  【Admin-only pages (both on GitHub Pages, both password-protected)】
 *   report.html   — builds a pivot report (employees × dates) and writes
 *                    it into the "report" sheet.
 *   schedule.html — bulk-adds rows to one category's schedule sheet
 *                    (schedule_A/S/N/Y — see SCHEDULE_CATEGORY_LABELS): pick
 *                    a date range + which weekdays practice falls on, plus
 *                    the (usually fixed) start time / hours / location, and
 *                    it creates one row per matching date. Keeps that sheet
 *                    sorted by date automatically (sortScheduleSheetByName()).
 * ══════════════════════════════════════════════════════════════
 */

const CONFIG = {
  SHEET_ID: '1tCaUQjiepw5tsJOqvk8uuFCDQsXrW3A50Vsmn4JrVGQ',

  TZ: 'Asia/Singapore',

  // Business-day boundary. With 4, punches between 00:00–03:59 count as the previous day.
  DAY_BOUNDARY_HOUR: 4,

  // Ignore a repeat of the same punch type within this many seconds (mis-taps / double reads).
  DEDUP_WINDOW_SEC: 60,

  // Default radius for FIXED locations (used when locations.radius_m is blank).
  DEFAULT_RADIUS_M: 100,

  // Reverse geocoding (PORTABLE only). Set to false if not needed.
  REVERSE_GEOCODE: true,

  // Fallback schedule used only when the schedules sheet has no row for that day
  // (a safety net for the normal workflow of entering hours per date by hand).
  DEFAULT_SCHEDULED_START: '09:00',
  DEFAULT_SCHEDULED_HOURS: 8,

  // The FIRST practice of a day accepts punches from this many minutes before
  // its start; every later practice that day opens when the previous one ends.
  // Used to decide which session a punch belongs to (live punch and report).
  CHECKIN_LEAD_MIN: 90,

  // Check-in GATE for categorized players (A/S/N/Y): on a day their
  // category has sessions in its schedule sheet, a Check In is only accepted
  // from this many minutes before a session starts until that session ends
  // (start + hours). On a day with nothing scheduled for the category, and
  // for uncategorized codes (e.g. E staff), check-in stays open all day.
  // Leave Early is never gated. See checkinGate().
  CHECKIN_OPEN_MIN: 45
};

const SHEETS = {
  EMPLOYEES: 'employees',
  DEVICES: 'devices',
  LOCATIONS: 'locations',
  EVENTS: 'punch_events',
  EVENTS_ARCHIVE: 'punch_events_archive', // rows older than 6 months land here — see archiveOldPunchEvents()
  CORRECTIONS: 'corrections',
  WEEKLY_SUMMARY: 'weekly_summary',
  REQUESTS: 'punch_requests'
};

const TYPE_LABEL = {
  IN: 'Check In', OUT: 'Leave Early'
};

// Schedules are split one sheet per player category, since different
// categories can now practice at different times/places on the same date.
// The category is derived from the first letter of the employee_code (e.g.
// A003 → 'A'); a code whose first letter isn't one of these (e.g. E-prefix
// staff) has no schedule sheet of its own, so findSchedule() always falls
// back to the CONFIG default for them (matched:false — never a "scheduled
// practice" for attendance-rate purposes).
const SCHEDULE_CATEGORY_LABELS = { A: 'National A', S: 'Sparring', N: 'National Service', Y: 'NYDS' };
const SCHEDULE_CATEGORIES = Object.keys(SCHEDULE_CATEGORY_LABELS); // ['A','S','N','Y']

function scheduleSheetName(category) {
  return 'schedule_' + category;
}

/** Maps an employee code to its schedule category ('A'/'S'/'N'/'Y'), or '' if it doesn't have one. */
function categoryForEmployee(employeeCode) {
  const c = String(employeeCode || '').trim().toUpperCase().charAt(0);
  return SCHEDULE_CATEGORIES.indexOf(c) !== -1 ? c : '';
}

// findSchedule() and distinctSessionStarts() both re-read a whole schedule
// sheet on every call; handleReport() calls them per (date, employee)
// column, which for a wide date range × the full roster is thousands of
// calls — enough repeated full-sheet reads to blow past the frontend's
// fetch timeout even though the report finishes and gets written. This
// caches each schedule sheet's contents for the lifetime of one request, so
// each sheet is actually read from Sheets at most once. resetScheduleCache()
// is called at the top of doPost() so a warm Apps Script execution context
// never serves another request's stale copy.
let _scheduleTableCache = null;

function resetScheduleCache() {
  _scheduleTableCache = {};
}

function getScheduleTable(sheetName) {
  if (!_scheduleTableCache) _scheduleTableCache = {};
  if (!_scheduleTableCache[sheetName]) {
    const t = readTable(sheetName);
    // Index rows by normalized business date once, so per-date lookups don't
    // re-scan (and re-format a Date cell for) every row of the sheet on each
    // call — the report makes thousands of such lookups.
    t.byDate = {};
    t.rows.forEach(r => {
      const d = normalizeDateStr(r.business_date);
      (t.byDate[d] = t.byDate[d] || []).push(r);
    });
    _scheduleTableCache[sheetName] = t;
  }
  return _scheduleTableCache[sheetName];
}

/** The rows of a schedule sheet for one business date ('yyyy-MM-dd'), from the per-request cache. */
function scheduleRowsForDate(sheetName, businessDateStr) {
  return getScheduleTable(sheetName).byDate[businessDateStr] || [];
}

const MODE_LABEL = {
  FIXED: 'Fixed', PORTABLE: 'Portable'
};


/* ════════════════════════════════════════════
   1. Entry points
   ════════════════════════════════════════════ */

function doPost(e) {
  resetSheetCache();
  resetScheduleCache();
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return json({ ok: false, error: 'BAD_REQUEST', message: 'The request was empty.' });
    }

    const req = JSON.parse(e.postData.contents);

    switch (req.action) {
      case 'register':      return json(handleRegister(req));
      case 'state':         return json(handleState(req));
      case 'punch':         return json(handlePunch(req));
      case 'report_meta':   return json(handleReportMeta(req));
      case 'report':        return json(handleReport(req));
      case 'schedule_meta':   return json(handleScheduleMeta(req));
      case 'add_schedule':    return json(handleAddSchedule(req));
      case 'sort_schedule':   return json(handleSortSchedule(req));
      case 'correction_meta': return json(handleCorrectionMeta(req));
      case 'find_events':     return json(handleFindEvents(req));
      case 'edit_event':      return json(handleEditEvent(req));
      case 'void_event':      return json(handleVoidEvent(req));
      case 'add_event':       return json(handleAddEvent(req));
      case 'get_notice':      return json(handleGetNotice(req));
      case 'set_notice':      return json(handleSetNotice(req));
      case 'request_meta':    return json(handleRequestMeta(req));
      case 'submit_request':  return json(handleSubmitRequest(req));
      case 'list_requests':   return json(handleListRequests(req));
      case 'approve_request': return json(handleApproveRequest(req));
      case 'approve_all_requests': return json(handleApproveAllRequests(req));
      case 'reject_request':  return json(handleRejectRequest(req));
      default:
        return json({ ok: false, error: 'BAD_ACTION', message: 'Unknown action.' });
    }

  } catch (err) {
    // Never swallow the exception silently — logging is essential for debugging.
    logError(err);
    return json({
      ok: false, error: 'SERVER',
      message: 'A server error occurred. Please contact your administrator.'
    });
  }
}

/**
 * doGet isn't used for punching, but is kept for deployment verification.
 * Opening /exec in a browser and seeing {"ok":true,...} confirms the deployment is public.
 */
function doGet() {
  return json({ ok: true, service: 'punch-api', time: new Date().toISOString() });
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}


/* ════════════════════════════════════════════
   2. Device registration
   ════════════════════════════════════════════ */

function handleRegister(req) {
  const code = String(req.employee_code || '').trim().toUpperCase();
  const pin  = String(req.pin || '').trim();

  if (!code || !pin) {
    return { ok: false, error: 'NOT_FOUND' };
  }

  const emp = findEmployee(code);
  if (!emp || !truthy(emp.is_active)) {
    return { ok: false, error: 'NOT_FOUND' };
  }

  if (hashPin(pin, emp.pin_salt) !== String(emp.pin_hash)) {
    return { ok: false, error: 'BAD_PIN' };
  }

  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  const now = new Date();

  appendRowByHeader(SHEETS.DEVICES, {
    token: token,
    employee_code: emp.employee_code,
    registered_at: now,
    last_used_at: now,
    label: String(req.label || '').slice(0, 60),
    is_active: true
  });

  return { ok: true, token: token, name: emp.name };
}


/* ════════════════════════════════════════════
   3. Initial state for the punch screen
   ════════════════════════════════════════════ */

function handleState(req) {
  const emp = authenticate(req.token);
  if (!emp) return { ok: false, error: 'AUTH' };

  const mode = validateMode(req.l);
  if (!mode) return { ok: false, error: 'BAD_MODE' };

  const last = getLastPunchToday(emp.employee_code);
  const notice = getAppNotice();
  const bDate = businessDate(new Date());

  return {
    ok: true,
    name: emp.name,
    employee_code: emp.employee_code,
    loc_mode: mode,
    loc_mode_label: MODE_LABEL[mode],
    practice_locations: listLocationsByType(mode),
    notice: notice.message,
    notice_updated_at: notice.updated_at,
    last: last ? {
      type: last.punch_type,
      type_label: TYPE_LABEL[last.punch_type] || last.punch_type,
      at_label: Utilities.formatDate(last.punched_at, CONFIG.TZ, 'HH:mm')
    } : null,
    // This player's sessions today (empty = check-in open all day). The page
    // greys out Check In outside [opens_ms, end_ms]; handlePunch() enforces it.
    sessions: sessionsForPlayer(emp.employee_code, bDate, getTodayEvents(emp.employee_code, bDate)),
    checkin_open_min: CONFIG.CHECKIN_OPEN_MIN,
    server_time_ms: Date.now()
  };
}


/* ════════════════════════════════════════════
   4. Recording a punch
   ════════════════════════════════════════════ */

function handlePunch(req) {
  const lock = LockService.getScriptLock();

  // Prevents concurrent punches from corrupting a row. Give up and ask the client to retry if the lock can't be acquired.
  try {
    lock.waitLock(20000);
  } catch (e) {
    return { ok: false, error: 'BUSY', message: 'The system is busy. Please try again.' };
  }

  try {
    const emp = authenticate(req.token);
    if (!emp) return { ok: false, error: 'AUTH' };

    const mode = validateMode(req.l);
    if (!mode) return { ok: false, error: 'BAD_MODE' };

    const type = String(req.type || '').toUpperCase();
    if (!TYPE_LABEL[type]) {
      return { ok: false, error: 'BAD_TYPE', message: 'Invalid punch type.' };
    }

    const practiceLoc = findLocationByType(req.practice_loc_id, mode);
    if (!practiceLoc) {
      return { ok: false, error: 'BAD_PRACTICE_LOC', message: 'Please select a practice location.' };
    }

    // ── Idempotency check: prevents an offline retry from being recorded twice
    const uuidKey = 'uuid:' + req.client_uuid;
    const cache = CacheService.getScriptCache();
    if (req.client_uuid && (cache.get(uuidKey) || existsUuid(req.client_uuid))) {
      return { ok: true, dedup: true, punched_at: new Date().toISOString(),
               loc_name: MODE_LABEL[mode], geo_status: 'OK' };
    }

    // ── Mis-tap guard: ignore an immediate repeat of the same punch type
    const last = getLastPunchToday(emp.employee_code);
    if (last && last.punch_type === type &&
        (new Date() - last.punched_at) < CONFIG.DEDUP_WINDOW_SEC * 1000) {
      return { ok: false, error: 'TOO_SOON' };
    }

    // ── Check-in gate: a categorized player can only Check In from
    // CHECKIN_OPEN_MIN before one of today's sessions until it ends.
    if (type === 'IN') {
      const gate = checkinGate(emp.employee_code, businessDate(new Date()), new Date());
      if (!gate.open) return { ok: false, error: 'CLOSED', message: gate.message };
    }

    // ── Location check: FIXED is verified against the coordinates of the
    // selected practice location; PORTABLE isn't verified, only the address is recorded.
    const geo = req.geo || { status: 'TIMEOUT' };
    let geoStatus = String(geo.status || 'TIMEOUT');
    let distance = '';
    let address  = '';

    if (geoStatus === 'OK' && isNum(geo.lat) && isNum(geo.lng)) {

      if (mode === 'FIXED' && isNum(practiceLoc.lat) && isNum(practiceLoc.lng)) {
        const radius = isNum(practiceLoc.radius_m) ? Number(practiceLoc.radius_m) : CONFIG.DEFAULT_RADIUS_M;
        distance = haversine(geo.lat, geo.lng, Number(practiceLoc.lat), Number(practiceLoc.lng));

        // Add GPS error margin to the allowed radius.
        // Without this, legitimate indoor Wi-Fi-based positioning gets rejected constantly.
        const tolerance = radius + Math.min(Number(geo.accuracy) || 0, 300);
        geoStatus = distance <= tolerance ? 'OK' : 'OUT_OF_RANGE';

      } else {
        // PORTABLE, or a practice location without coordinates set: skip verification, just log the address.
        address = CONFIG.REVERSE_GEOCODE ? reverseGeocode(geo.lat, geo.lng) : '';
      }
    }

    // ── Compute worked hours.
    // If there's a Check In with no Leave Early, the employee is treated as having
    // worked the full scheduled hours. Arriving late or leaving early both reduce
    // the total. Multiple Check In / Leave Early pairs in one day (split shifts)
    // are supported.
    const now = new Date();
    const bDate = businessDate(now);
    const todaySoFar = getTodayEvents(emp.employee_code, bDate);
    const schedule = findSchedule(bDate, emp.employee_code, practiceLoc.loc_id, now);
    const worked = computeDayWorked(
      schedule, bDate, todaySoFar.concat([{ type: type, punched_at: now }]));

    // ── Append the row. The server clock is authoritative for the timestamp.
    // Writing by header name means the values stay correct even if the sheet's
    // physical column order has drifted from the definition order.
    appendRowByHeader(SHEETS.EVENTS, {
      event_id: Utilities.getUuid(),
      employee_code: emp.employee_code,
      employee_name: emp.name,
      loc_id: mode,
      loc_name: MODE_LABEL[mode],
      punched_at: now,
      punch_type: type,
      practice_loc_id: practiceLoc.loc_id,
      practice_loc_name: practiceLoc.name,
      business_date: bDate,
      lat: isNum(geo.lat) ? geo.lat : '',
      lng: isNum(geo.lng) ? geo.lng : '',
      accuracy_m: isNum(geo.accuracy) ? Math.round(Number(geo.accuracy)) : '',
      distance_m: distance,
      geo_status: geoStatus,
      address: address,
      client_uuid: req.client_uuid || '',
      client_time: req.client_time || '',
      user_agent: String(req.ua || '').slice(0, 60),
      is_voided: false,
      worked_hours: worked.hours,
      worked_minutes: worked.minutes
    });

    if (req.client_uuid) cache.put(uuidKey, '1', 21600); // 6 hours

    return {
      ok: true,
      type: type,
      punched_at: now.toISOString(),
      loc_name: MODE_LABEL[mode],
      geo_status: geoStatus,
      distance: distance,
      address: address,
      practice_loc_label: practiceLoc.name,
      day_worked_hours: worked.hours,
      day_worked_minutes: worked.minutes,
      scheduled_hours: schedule ? Number(schedule.scheduled_hours) : ''
    };

  } finally {
    lock.releaseLock();
  }
}


/* ════════════════════════════════════════════
   5. Authentication and data lookups
   ════════════════════════════════════════════ */

function authenticate(token) {
  if (!token) return null;

  const t = readTable(SHEETS.DEVICES);
  for (let i = 0; i < t.rows.length; i++) {
    const d = t.rows[i];
    if (String(d.token) === String(token) && truthy(d.is_active)) {
      // Update last-used timestamp (used to spot dormant devices).
      t.sheet.getRange(i + 2, t.col.last_used_at + 1).setValue(new Date());
      return findEmployee(d.employee_code);
    }
  }
  return null;
}

function findEmployee(code) {
  const t = readTable(SHEETS.EMPLOYEES);
  const key = String(code).trim().toUpperCase();
  for (const e of t.rows) {
    if (String(e.employee_code).trim().toUpperCase() === key) return e;
  }
  return null;
}

/**
 * The l parameter is not a specific location ID — it represents the link's
 * mode (FIXED / PORTABLE). Since only these two shared links are distributed,
 * we validate the mode string directly instead of looking up an individual
 * row in the locations sheet.
 */
function validateMode(l) {
  const m = String(l || '').trim().toUpperCase();
  return (m === 'FIXED' || m === 'PORTABLE') ? m : null;
}

/** For the practice-location buttons. Only locations rows whose type matches the link's mode are considered. */
function findLocationByType(locId, type) {
  if (!locId) return null;
  const t = readTable(SHEETS.LOCATIONS);
  const key = String(locId).trim();
  for (const s of t.rows) {
    if (String(s.loc_id).trim() === key && truthy(s.is_active) &&
        String(s.type).trim().toUpperCase() === type) return s;
  }
  return null;
}

function listLocationsByType(type) {
  const t = readTable(SHEETS.LOCATIONS);
  return t.rows
    .filter(s => truthy(s.is_active) && String(s.type).trim().toUpperCase() === type)
    .map(s => ({ id: String(s.loc_id), label: String(s.name) }));
}

/**
 * Treats a row as "not filled in" if scheduled_start / scheduled_hours is blank or invalid.
 * Using such a row as-is would silently leave that day's worked hours blank.
 */
function isValidSchedule(r) {
  const startStr = normalizeTimeStr(r.scheduled_start);
  const hours = Number(r.scheduled_hours);
  return !!startStr && r.scheduled_hours !== '' && r.scheduled_hours !== null &&
         r.scheduled_hours !== undefined && isNum(hours) && hours > 0;
}

/**
 * Finds the scheduled hours for a given day, employee, and practice location.
 * Schedules live one sheet per category (schedule_A/S/N/Y — see
 * categoryForEmployee()); an employee whose code doesn't map to one of those
 * categories (e.g. E-prefix staff) has no schedule sheet at all, so this
 * always falls straight to the CONFIG default (matched:false) for them.
 *
 * Within that category's sheet, employee_code and practice_loc_id are both
 * optional — a blank employee_code means "everyone in this category", and a
 * blank practice_loc_id means "any location". Passing '' for practiceLocId
 * means the same thing from the caller's side — "don't restrict by
 * location" — so a row with a specific location still matches; handleReport()
 * always calls with '' since it has no location filter of its own. Different
 * players in the same category can therefore have
 * have different hours depending on which location they're checking in at
 * (per-location rows). The same location can also have more than one
 * session on the same day (e.g. a morning and an evening session at AQC) —
 * referenceTime (the actual punch time, when known) disambiguates between
 * them; see below.
 *
 * The most specific match wins, in this order:
 *   1. this employee + this location
 *   2. this employee + any location
 *   3. any employee   + this location
 *   4. any employee   + any location (fully blanket row)
 * Rows with a blank/invalid start time or hours are skipped in favor of the
 * next candidate. If nothing matches, falls back to the CONFIG default
 * (a safety net).
 *
 * When multiple rows tie at the same specificity (e.g. two AQC sessions on
 * the same day), referenceTime picks whichever session's scheduled_start is
 * closest to it — otherwise a 05:39 check-in could get matched against an
 * 18:30 session just because it happens to sort last. Pass the actual punch
 * time whenever one is available. Only when referenceTime is omitted (e.g.
 * summing scheduled hours for a whole date range with no single punch to
 * anchor to) does the tie-break fall back to "the last matching row wins".
 */
function findSchedule(businessDateStr, employeeCode, practiceLocId, referenceTime) {
  const category = categoryForEmployee(employeeCode);
  if (!category) {
    return {
      business_date: businessDateStr,
      employee_code: '',
      practice_loc_id: '',
      scheduled_start: CONFIG.DEFAULT_SCHEDULED_START,
      scheduled_hours: CONFIG.DEFAULT_SCHEDULED_HOURS,
      matched: false
    };
  }

  const dayRows = scheduleRowsForDate(scheduleSheetName(category), businessDateStr);
  const code = String(employeeCode || '').trim().toUpperCase();
  const loc = String(practiceLocId || '').trim().toUpperCase();

  let best = null;
  let bestScore = -1;
  let bestDiff = Infinity;

  for (const r of dayRows) {
    if (!isValidSchedule(r)) continue;

    const rowCode = String(r.employee_code || '').trim().toUpperCase();
    if (rowCode && rowCode !== code) continue; // row is for a different specific employee

    const rowLoc = String(r.practice_loc_id || '').trim().toUpperCase();
    if (loc && rowLoc && rowLoc !== loc) continue; // row is for a different specific location

    const score = (rowCode ? 2 : 0) + (rowLoc ? 1 : 0);
    if (score < bestScore) continue; // a less specific row never overrides a better one

    let diff = 0;
    if (referenceTime) {
      const rowStart = parseDateTime(businessDateStr, normalizeTimeStr(r.scheduled_start));
      // A session is "open" for a punch from the END of the previous session
      // that day (same sheet), or CHECKIN_LEAD_MIN before its start if it is
      // the first one. Among open sessions the latest-starting one wins
      // (smallest diff); if none is open yet, the earliest upcoming wins.
      let prevEnd = -Infinity;
      for (const o of dayRows) {
        if (!isValidSchedule(o)) continue;
        const oStart = parseDateTime(businessDateStr, normalizeTimeStr(o.scheduled_start));
        if (oStart.getTime() >= rowStart.getTime()) continue;
        prevEnd = Math.max(prevEnd, oStart.getTime() + Number(o.scheduled_hours) * 3600000);
      }
      const openFrom = prevEnd === -Infinity
        ? rowStart.getTime() - CONFIG.CHECKIN_LEAD_MIN * 60000
        : Math.min(prevEnd, rowStart.getTime());
      diff = referenceTime.getTime() >= openFrom
        ? referenceTime.getTime() - openFrom
        : 1e15 + (rowStart.getTime() - referenceTime.getTime());
    }

    if (score > bestScore) {
      // Strictly more specific — always take it, resetting the time tiebreak.
      best = r; bestScore = score; bestDiff = diff;
    } else if (!referenceTime || diff <= bestDiff) {
      // Equally specific: with a reference time, the closer session wins;
      // without one, the last matching row wins (old behavior).
      best = r; bestDiff = diff;
    }
  }

  if (best) {
    best.matched = true;
    return best;
  }
  return {
    business_date: businessDateStr,
    employee_code: '',
    practice_loc_id: '',
    scheduled_start: CONFIG.DEFAULT_SCHEDULED_START,
    scheduled_hours: CONFIG.DEFAULT_SCHEDULED_HOURS,
    matched: false
  };
}

/**
 * Computes worked hours for the day.
 *   - Each Check In → Leave Early pair adds up the time in that window.
 *   - A Check In with no matching Leave Early is assumed to run until the
 *     scheduled end time.
 *   - Every window is clipped to [scheduled start, scheduled end]
 *     (arriving late or leaving early both shrink it below the scheduled hours).
 *   - The day's total never exceeds the scheduled hours.
 * Returns both hours (2 decimal places) and minutes (integer). Minutes is the
 * raw value, useful for tracking early leavers precisely without being
 * rounded away by the hours figure.
 */
function computeDayWorked(schedule, businessDateStr, events) {
  if (!schedule) return { hours: '', minutes: '' };

  const startStr = normalizeTimeStr(schedule.scheduled_start);
  const hours = Number(schedule.scheduled_hours);
  if (!startStr || !isNum(hours)) return { hours: '', minutes: '' };

  const start = parseDateTime(businessDateStr, startStr);
  const end = new Date(start.getTime() + hours * 3600000);

  const sorted = events.slice().sort((a, b) => a.punched_at - b.punched_at);
  let totalMs = 0;
  let pendingIn = null;

  sorted.forEach(ev => {
    if (ev.type === 'IN') {
      if (pendingIn === null) pendingIn = ev.punched_at;
    } else if (ev.type === 'OUT' && pendingIn !== null) {
      const s = new Date(Math.max(pendingIn.getTime(), start.getTime()));
      const e = new Date(Math.min(ev.punched_at.getTime(), end.getTime()));
      totalMs += Math.max(0, e.getTime() - s.getTime());
      pendingIn = null;
    }
  });

  if (pendingIn !== null) {
    const s = new Date(Math.max(pendingIn.getTime(), start.getTime()));
    totalMs += Math.max(0, end.getTime() - s.getTime());
  }

  const cappedMs = Math.min(hours * 3600000, totalMs);
  return {
    hours: Math.round(cappedMs / 3600000 * 100) / 100,
    minutes: Math.round(cappedMs / 60000)
  };
}

/**
 * Returns the distinct scheduled_start times (zero-padded 'HH:mm', sorted
 * ascending) across the given categories' schedule sheets for this date. An
 * empty result means no practice was scheduled that day for any of these
 * categories — handleReport() uses that to drop the date from the report
 * entirely, and a non-empty result to detect a day with more than one
 * session so it can split that date into separate per-session columns
 * instead of merging every session's punches into one.
 */
function distinctSessionStarts(businessDateStr, categories) {
  const starts = {};
  categories.forEach(cat => {
    scheduleRowsForDate(scheduleSheetName(cat), businessDateStr).forEach(r => {
      if (!isValidSchedule(r)) return;
      starts[padTimeStr(r.scheduled_start)] = true;
    });
  });
  return Object.keys(starts).sort();
}

/**
 * End time (epoch ms) of each session in `starts` (as returned by
 * distinctSessionStarts(), same order): start + the longest scheduled_hours
 * among rows sharing that start.
 */
function distinctSessionEnds(businessDateStr, categories, starts) {
  const maxHours = {};
  categories.forEach(cat => {
    scheduleRowsForDate(scheduleSheetName(cat), businessDateStr).forEach(r => {
      if (!isValidSchedule(r)) return;
      const k = padTimeStr(r.scheduled_start);
      maxHours[k] = Math.max(maxHours[k] || 0, Number(r.scheduled_hours));
    });
  });
  return starts.map(s =>
    parseDateTime(businessDateStr, s).getTime() +
    (maxHours[s] || 0) * 3600000);
}

/**
 * Splits one day's full event list into one sub-list per session. A Check
 * In belongs to the latest session that is already "open" for it: session 1
 * opens CONFIG.CHECKIN_LEAD_MIN (90 min) before its start; every later
 * session opens when the previous session ENDS (start + hours). A Check In
 * earlier than every window goes to session 1. Leave Early punches stay
 * with the session of the Check In before them, and the session index never
 * moves backwards within a day.
 *
 * endsMs: end time (epoch ms) of each session in `starts`, same order — see
 * distinctSessionEnds().
 */
function splitBySession(dayEvents, starts, businessDateStr, endsMs) {
  const sorted = dayEvents.slice().sort((a, b) => a.punched_at - b.punched_at);
  const buckets = starts.map(() => []);
  const openFrom = starts.map((s, i) => {
    const startMs = parseDateTime(businessDateStr, s).getTime();
    return i === 0 ? startMs - CONFIG.CHECKIN_LEAD_MIN * 60000 : Math.min(endsMs[i - 1], startMs);
  });
  let idx = 0;
  sorted.forEach(ev => {
    if (ev.type === 'IN') {
      // A Check In belongs to the latest session already open for it
      // (CHECKIN_LEAD_MIN before start); earlier than all → session 1.
      let target = 0;
      for (let i = 0; i < starts.length; i++) {
        if (ev.punched_at.getTime() >= openFrom[i]) target = i;
      }
      idx = Math.max(idx, target); // never move backwards within a day
    }
    buckets[idx].push(ev);
  });
  return buckets;
}

/**
 * Recomputes one employee's worked hours for one business date from that
 * day's raw punch_events rows, using whatever is CURRENTLY in the schedules
 * sheet. This is the single source of truth used by both buildWeeklySummary()
 * and handleReport() — neither one trusts the worked_hours/worked_minutes
 * columns already sitting in punch_events, so correcting a schedule after
 * the fact (a last-minute change entered once practice is over) is picked
 * up automatically the next time either is (re-)generated, with no separate
 * recompute step.
 *
 * dayEvents must contain every non-voided event for this employee on this
 * date, regardless of practice location — all of them are needed to pair
 * Check In / Leave Early correctly. The schedule is looked up against the
 * *last* event's practice location and timestamp, matching how handlePunch()
 * decides it live (each punch recomputes the whole day using its own location
 * and time, so whichever punch was most recent is what determines the day's
 * total — the timestamp also disambiguates between multiple same-day sessions
 * at the same location, e.g. a morning and an evening practice at AQC).
 *
 * If nothing actually matched (schedule.matched is false — no real schedule
 * row exists for this employee on this date, only the CONFIG fallback),
 * this returns 0 hours rather than crediting the fallback's default window.
 * That fallback exists for handlePunch()'s live confirmation screen, where
 * showing *something* sensible before that day's schedule has been entered
 * is useful — but here, for report/weekly-summary aggregation and for
 * refreshing a punch's worked_hours snapshot after a correction, crediting
 * it would silently invent hours (commonly the full default, e.g. 8h) for
 * a day nothing was actually scheduled for this employee.
 */
function recomputeDayWorked(employeeCode, businessDateStr, dayEvents) {
  if (!dayEvents.length) return { hours: 0, minutes: 0, matched: false };
  const sorted = dayEvents.slice().sort((a, b) => a.punched_at - b.punched_at);
  const lastEvent = sorted[sorted.length - 1];
  const schedule = findSchedule(businessDateStr, employeeCode, lastEvent.practice_loc_id, lastEvent.punched_at);
  if (!schedule.matched) return { hours: 0, minutes: 0, matched: false };
  const worked = computeDayWorked(schedule, businessDateStr, sorted);
  return {
    hours: isNum(worked.hours) ? worked.hours : 0,
    minutes: isNum(worked.minutes) ? worked.minutes : 0,
    matched: true
  };
}

/**
 * Today's training sessions for one player, from their category's schedule
 * sheet (schedule_A/S/N/Y), oldest first. Used by the check-in screen to
 * show the player's own schedule, and by checkinGate() to decide whether a
 * Check In is allowed right now.
 *
 * A row applies when its employee_code is blank (whole category) or this
 * player. Rows sharing a start time are one session: the most specific row
 * wins (this player over the whole category, a named location over "any"),
 * the same precedence findSchedule() uses. Uncategorized codes get [].
 *
 * todayEvents (optional, from getTodayEvents()) marks each session with the
 * time the player checked in for it: the first Check In inside that
 * session's window [opens, end] not already claimed by an earlier session.
 */
function sessionsForPlayer(employeeCode, businessDateStr, todayEvents) {
  const category = categoryForEmployee(employeeCode);
  if (!category) return [];
  const code = String(employeeCode || '').trim().toUpperCase();

  const byStart = {};
  scheduleRowsForDate(scheduleSheetName(category), businessDateStr).forEach(r => {
    if (!isValidSchedule(r)) return;
    const rowCode = String(r.employee_code || '').trim().toUpperCase();
    if (rowCode && rowCode !== code) return;
    const start = padTimeStr(r.scheduled_start);
    const score = (rowCode ? 2 : 0) + (String(r.practice_loc_id || '').trim() ? 1 : 0);
    if (!byStart[start] || score >= byStart[start].score) byStart[start] = { row: r, score: score };
  });
  const starts = Object.keys(byStart).sort();
  if (!starts.length) return [];

  const locNames = {};
  readTable(SHEETS.LOCATIONS).rows.forEach(l => { locNames[String(l.loc_id).trim()] = String(l.name); });
  const hhmm = ms => Utilities.formatDate(new Date(ms), CONFIG.TZ, 'HH:mm');
  const claimed = new Set();

  return starts.map(start => {
    const r = byStart[start].row;
    const startMs = parseDateTime(businessDateStr, start).getTime();
    const endMs = startMs + Number(r.scheduled_hours) * 3600000;
    const opensMs = startMs - CONFIG.CHECKIN_OPEN_MIN * 60000;
    const locId = String(r.practice_loc_id || '').trim();

    let checkedInAt = '';
    (todayEvents || []).some((ev, i) => {
      const t = ev.punched_at.getTime();
      if (ev.type !== 'IN' || claimed.has(i) || t < opensMs || t > endMs) return false;
      claimed.add(i);
      checkedInAt = hhmm(t);
      return true;
    });

    return {
      start: start,
      end: hhmm(endMs),
      hours: Number(r.scheduled_hours),
      loc_id: locId,
      loc_name: locId ? (locNames[locId] || locId) : '',
      note: String(r.note || '').trim(),
      opens_label: hhmm(opensMs),
      opens_ms: opensMs,
      start_ms: startMs,
      end_ms: endMs,
      checked_in_at: checkedInAt
    };
  });
}

/**
 * Whether a Check In is allowed at `now` for this player (CONFIG.CHECKIN_OPEN_MIN).
 * Open when the player has no sessions today (uncategorized, or nothing
 * scheduled for the category), or when now falls inside some session's
 * window [start − CHECKIN_OPEN_MIN, end]. Otherwise closed, with a message
 * naming the next session's opening time, or saying the day's training is over.
 */
function checkinGate(employeeCode, businessDateStr, now) {
  const sessions = sessionsForPlayer(employeeCode, businessDateStr);
  if (!sessions.length) return { open: true };
  const t = now.getTime();
  if (sessions.some(s => t >= s.opens_ms && t <= s.end_ms)) return { open: true };

  const next = sessions.find(s => s.opens_ms > t);
  if (next) {
    return {
      open: false,
      message: `Check-in for the ${next.start} session${next.loc_name ? ' at ' + next.loc_name : ''} opens at ${next.opens_label}.`
    };
  }
  return {
    open: false,
    message: 'Today’s training has ended, so check-in is closed. If you attended, please report a missed punch.'
  };
}

/**
 * Returns all of this employee's punches for today, oldest first.
 * Scans backward from the end of the sheet, so performance doesn't
 * degrade as the row count grows.
 */
function getTodayEvents(code, businessDateStr) {
  const sh = sheet(SHEETS.EVENTS);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const t = readHeader(SHEETS.EVENTS);
  const from = Math.max(2, lastRow - 500);
  const values = sh.getRange(from, 1, lastRow - from + 1, sh.getLastColumn()).getValues();

  const out = [];
  for (const r of values) {
    if (String(r[t.col.employee_code]) !== String(code)) continue;
    if (truthy(r[t.col.is_voided])) continue;
    if (normalizeDateStr(r[t.col.business_date]) !== businessDateStr) continue;
    out.push({ type: String(r[t.col.punch_type]), punched_at: new Date(r[t.col.punched_at]) });
  }
  out.sort((a, b) => a.punched_at - b.punched_at);
  return out;
}

function getLastPunchToday(code) {
  const events = getTodayEvents(code, businessDate(new Date()));
  if (!events.length) return null;
  const last = events[events.length - 1];
  return { punch_type: last.type, punched_at: last.punched_at };
}

/**
 * All non-voided events for one employee on one business date, oldest
 * first, with practice_loc_id included (needed by recomputeDayWorked()).
 * Unlike getTodayEvents(), this scans the whole sheet rather than just the
 * last 500 rows — it's used by the punch-correction tool, which edits
 * arbitrary historical dates, not only today's fast path.
 */
function getDayEvents(code, businessDateStr) {
  const t = readHeader(SHEETS.EVENTS);
  const lastRow = t.sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();
  const out = [];
  values.forEach(r => {
    if (String(r[t.col.employee_code]).trim().toUpperCase() !== String(code).trim().toUpperCase()) return;
    if (truthy(r[t.col.is_voided])) return;
    if (normalizeDateStr(r[t.col.business_date]) !== businessDateStr) return;
    out.push({
      type: String(r[t.col.punch_type]),
      punched_at: new Date(r[t.col.punched_at]),
      practice_loc_id: String(r[t.col.practice_loc_id] || '')
    });
  });
  out.sort((a, b) => a.punched_at - b.punched_at);
  return out;
}

function existsUuid(uuid) {
  const sh = sheet(SHEETS.EVENTS);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return false;

  const t = readHeader(SHEETS.EVENTS);
  const from = Math.max(2, lastRow - 200);
  const col = sh.getRange(from, t.col.client_uuid + 1, lastRow - from + 1, 1).getValues();
  return col.some(r => String(r[0]) === String(uuid));
}


/* ════════════════════════════════════════════
   6. Utilities
   ════════════════════════════════════════════ */

// Request-scoped cache for the opened Spreadsheet, its Sheet objects, and
// each sheet's header row. Nearly every helper function (authenticate(),
// findEmployee(), findLocationByType(), getTodayEvents(), findSchedule(),
// ...) opens its own sheet independently, so a single request like
// handleState() or handlePunch() ends up calling SpreadsheetApp.openById()
// and re-reading the header row many times over — pure overhead, since
// neither the spreadsheet handle nor a sheet's header row ever changes
// within one request (only data ROWS do, via writes). Caching just those
// two things is safe even across a write-then-read within the same
// request: Sheet/Range objects are live references, so a cached Sheet
// object still reflects the latest rows when read again later. Actual data
// rows are deliberately NOT cached here, to avoid ever serving a stale
// snapshot to code that reads its own writes back (e.g. handleEditEvent()
// writing a row, then getDayEvents() reading the day fresh afterward).
// Reset at the top of every doPost() call so nothing leaks between requests
// on a warm execution context.
let _ss = null;
let _sheetObjCache = null;
let _headerCache = null;

function resetSheetCache() {
  _ss = null;
  _sheetObjCache = {};
  _headerCache = {};
}

function sheet(name) {
  if (!_sheetObjCache) _sheetObjCache = {};
  if (_sheetObjCache[name]) return _sheetObjCache[name];
  if (!_ss) _ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const sh = _ss.getSheetByName(name);
  if (!sh) throw new Error('Sheet not found: ' + name + ' → run setup()');
  _sheetObjCache[name] = sh;
  return sh;
}

/** Builds a column-name → index map from the header row (so column reordering doesn't break anything). */
function readHeader(name) {
  if (!_headerCache) _headerCache = {};
  if (_headerCache[name]) return _headerCache[name];
  const sh = sheet(name);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const col = {};
  headers.forEach((h, i) => col[String(h).trim()] = i);
  const result = { sheet: sh, headers: headers, col: col };
  _headerCache[name] = result;
  return result;
}

function readTable(name) {
  const t = readHeader(name);
  const lastRow = t.sheet.getLastRow();
  const rows = [];
  if (lastRow >= 2) {
    const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();
    for (const v of values) {
      const o = {};
      t.headers.forEach((h, i) => o[String(h).trim()] = v[i]);
      rows.push(o);
    }
  }
  return { sheet: t.sheet, col: t.col, headers: t.headers, rows: rows };
}

/**
 * Appends a row keyed by header name, instead of a positional appendRow([...]) array,
 * so values still land in the right column even if the sheet's physical column
 * order has drifted from the definition order after past column additions.
 */
function appendRowByHeader(name, valuesObj) {
  const t = readHeader(name);
  const row = new Array(t.headers.length).fill('');
  t.headers.forEach((h, i) => {
    const key = String(h).trim();
    if (Object.prototype.hasOwnProperty.call(valuesObj, key)) row[i] = valuesObj[key];
  });
  t.sheet.appendRow(row);
}

/** Accepts both a real checkbox true and the string "TRUE". */
function truthy(v) {
  if (v === true) return true;
  const s = String(v).trim().toUpperCase();
  return s === 'TRUE' || s === 'YES' || s === '1' || s === 'Y';
}

function isNum(v) {
  return v !== null && v !== undefined && v !== '' && !isNaN(Number(v));
}

/** Business day. Punches before the boundary hour count as the previous day (for night shifts crossing midnight). */
function businessDate(d) {
  const shifted = new Date(d.getTime() - CONFIG.DAY_BOUNDARY_HOUR * 3600 * 1000);
  return Utilities.formatDate(shifted, CONFIG.TZ, 'yyyy-MM-dd');
}

/** Adds n days (can be negative) to a 'yyyy-MM-dd' string. Used to compute the weekly summary range. */
function addDays(dateStr, n) {
  const d = Utilities.parseDate(dateStr, CONFIG.TZ, 'yyyy-MM-dd');
  return Utilities.formatDate(new Date(d.getTime() + n * 86400000), CONFIG.TZ, 'yyyy-MM-dd');
}

/** Returns the Monday ('yyyy-MM-dd') of the week containing this date. */
function mondayOfWeek(dateStr) {
  const d = Utilities.parseDate(dateStr, CONFIG.TZ, 'yyyy-MM-dd');
  const day = d.getDay(); // 0=Sun,1=Mon,...6=Sat
  const diff = day === 0 ? -6 : 1 - day;
  return Utilities.formatDate(new Date(d.getTime() + diff * 86400000), CONFIG.TZ, 'yyyy-MM-dd');
}

/** Spreadsheet date cells can come back as a Date object, so normalize to a plain string. */
function normalizeDateStr(v) {
  if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TZ, 'yyyy-MM-dd');
  return String(v || '').trim();
}

/** Parses a business date ('yyyy-MM-dd') plus a time ('HH:mm') in the script timezone. */
function parseDateTime(dateStr, timeStr) {
  return Utilities.parseDate(dateStr + ' ' + timeStr, CONFIG.TZ, 'yyyy-MM-dd HH:mm');
}

/** Time cells can also come back as a Date object (1899-12-30 + time), so normalize to HH:mm. */
function normalizeTimeStr(v) {
  if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TZ, 'HH:mm');
  return String(v || '').trim();
}

/** Zero-pads a time string to 'HH:mm' (e.g. "9:30" -> "09:30") so it sorts correctly as plain text. */
function padTimeStr(v) {
  const s = normalizeTimeStr(v);
  const m = s.match(/^(\d{1,2}):(\d{2})$/);
  return m ? m[1].padStart(2, '0') + ':' + m[2] : s;
}

/** Distance between two points, in meters. */
function haversine(lat1, lng1, lat2, lng2) {
  const R = 6371000, rad = d => d * Math.PI / 180;
  const dLat = rad(lat2 - lat1), dLng = rad(lng2 - lng1);
  const a = Math.sin(dLat / 2) ** 2 +
            Math.cos(rad(lat1)) * Math.cos(rad(lat2)) * Math.sin(dLng / 2) ** 2;
  return Math.round(R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a)));
}

/** Reverse geocoding. A failure here must never block the punch itself. */
function reverseGeocode(lat, lng) {
  const key = 'geo:' + Number(lat).toFixed(4) + ',' + Number(lng).toFixed(4);
  const cache = CacheService.getScriptCache();
  const hit = cache.get(key);
  if (hit !== null) return hit;

  try {
    const res = Maps.newGeocoder().setLanguage('en').reverseGeocode(lat, lng);
    const addr = (res.results && res.results[0]) ? res.results[0].formatted_address : '';
    cache.put(key, addr, 21600);
    return addr;
  } catch (e) {
    return '';
  }
}

/** PINs are never stored in plain text — salted + peppered SHA-256. */
function hashPin(pin, salt) {
  const pepper = PropertiesService.getScriptProperties().getProperty('PEPPER') || '';
  const raw = String(salt) + '|' + String(pin) + '|' + pepper;
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return bytes.map(b => ((b & 0xFF) + 0x100).toString(16).slice(1)).join('');
}

function logError(err) {
  console.error(err.stack || err.message || err);
  try {
    const sh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName('errors');
    if (sh) sh.appendRow([new Date(), String(err.message || err), String(err.stack || '')]);
  } catch (e) { /* A logging failure must not stop the main flow. */ }
}


/* ════════════════════════════════════════════
   7. Initial setup (run manually from the editor)
   ════════════════════════════════════════════ */

/**
 * Run this once, the first time.
 * Creates the required sheets, headers, and pepper. Never touches an existing sheet's data.
 * If an existing sheet is missing a column, it's appended at the end (existing data is preserved).
 */
function setup() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  ss.setSpreadsheetTimeZone(CONFIG.TZ);

  const eventColumns = ['event_id', 'employee_code', 'employee_name', 'loc_id', 'loc_name',
                        'punched_at', 'punch_type', 'practice_loc_id', 'practice_loc_name',
                        'business_date', 'lat', 'lng', 'accuracy_m', 'distance_m', 'geo_status',
                        'address', 'client_uuid', 'client_time', 'user_agent', 'is_voided',
                        'worked_hours', 'worked_minutes'];

  const defs = {
    [SHEETS.EMPLOYEES]: ['employee_code', 'name', 'email', 'pin_salt', 'pin_hash', 'is_active'],
    [SHEETS.DEVICES]:   ['token', 'employee_code', 'registered_at', 'last_used_at', 'label', 'is_active'],
    [SHEETS.LOCATIONS]: ['loc_id', 'name', 'type', 'lat', 'lng', 'radius_m', 'is_active'],
    [SHEETS.EVENTS]: eventColumns,
    [SHEETS.EVENTS_ARCHIVE]: eventColumns,
    [SHEETS.CORRECTIONS]: ['correction_id', 'original_event_id', 'employee_code', 'field',
                           'old_value', 'new_value', 'reason', 'requested_by', 'approved_by', 'corrected_at'],
    [SHEETS.WEEKLY_SUMMARY]: ['week_start', 'week_end', 'employee_code', 'employee_name',
                              'worked_hours', 'worked_minutes', 'generated_at'],
    [SHEETS.REQUESTS]: ['request_id', 'employee_code', 'employee_name', 'business_date',
                        'practice_loc_id', 'practice_loc_name', 'arrival_time', 'has_early_leave',
                        'departure_time', 'reason', 'status', 'submitted_at', 'reviewed_at',
                        'reviewed_by', 'review_note', 'arrival_event_id', 'departure_event_id'],
    'errors': ['at', 'message', 'stack']
  };

  const scheduleColumns = ['business_date', 'employee_code', 'practice_loc_id', 'scheduled_start', 'scheduled_hours', 'note'];
  SCHEDULE_CATEGORIES.forEach(cat => { defs[scheduleSheetName(cat)] = scheduleColumns; });

  Object.keys(defs).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(defs[name]);
      sh.getRange(1, 1, 1, defs[name].length).setFontWeight('bold');
      sh.setFrozenRows(1);
    } else {
      // Append only the columns missing from an existing sheet (never reorders or deletes data).
      const existing = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
      const missing = defs[name].filter(h => existing.indexOf(h) === -1);
      if (missing.length) {
        sh.getRange(1, existing.length + 1, 1, missing.length).setValues([missing]);
        sh.getRange(1, existing.length + 1, 1, missing.length).setFontWeight('bold');
      }
    }
  });

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PEPPER')) {
    props.setProperty('PEPPER', Utilities.getUuid() + Utilities.getUuid());
  }

  // Seed one sample practice location of each type (edit the coordinates for the real site).
  // A FIXED row shows up on the l=FIXED link; a PORTABLE row shows up on the l=PORTABLE link.
  const loc = ss.getSheetByName(SHEETS.LOCATIONS);
  if (loc.getLastRow() === 1) {
    appendRowByHeader(SHEETS.LOCATIONS,
      { loc_id: 'HQ01', name: 'Main Entrance', type: 'FIXED', lat: 1.3521, lng: 103.8198, radius_m: 100, is_active: true });
    appendRowByHeader(SHEETS.LOCATIONS,
      { loc_id: 'MOBILE_A01', name: 'Off-site A', type: 'PORTABLE', lat: '', lng: '', radius_m: '', is_active: true });
  }

  Logger.log('Setup complete. Run addEmployees() next.' +
             ' Enter each date\'s scheduled hours into the schedules sheet, and practice locations (type=FIXED/PORTABLE) into the locations sheet.' +
             ' To automate the weekly summary, run installWeeklyTrigger() once.');
}

/**
 * Bulk-registers employees and issues initial PINs.
 * Edit the list below before running; distribute the PINs shown in the log to each person.
 * PINs are stored hashed, so they can never be shown again after this — record them now.
 */
function addEmployees() {
  const list = [
    { code: 'E001', name: 'Kan', email: '' },
    { code: 'E002', name: 'Kenta', email: '' },
    { code: 'E003', name: 'Rio', email: '' },
    { code: 'E004', name: 'Issei', email: '' },
    { code: 'E005', name: 'Vincent', email: '' },
    { code: 'E006', name: 'Kai Yang', email: '' },
    { code: 'E007', name: 'Shizuki', email: '' },
    { code: 'E008', name: 'Suzuku', email: '' },
    { code: 'E009', name: 'Yusuke', email: '' },
    { code: 'A001', name: 'Ken', email: '' },
    { code: 'A002', name: 'Zhi Zhi', email: '' },
    { code: 'A003', name: 'Al', email: '' },
    { code: 'A004', name: 'CK', email: '' },
    { code: 'A005', name: 'Darren', email: '' },
    { code: 'A006', name: 'Wai Chun', email: '' },
    { code: 'A007', name: 'Dominic', email: '' },
    { code: 'A008', name: 'Nicholas', email: '' },
    { code: 'A009', name: 'Sanjiv', email: '' },
    { code: 'A010', name: 'Wen Zhe', email: '' },
    { code: 'A011', name: 'Derek', email: '' },
    { code: 'A012', name: 'Shaunn', email: '' },
    { code: 'A013', name: 'Isaac', email: '' },
    { code: 'A014', name: 'Ivaac', email: '' },
    { code: 'A015', name: 'Matthias', email: '' },
    { code: 'A016', name: 'Justin', email: '' },
    { code: 'A017', name: 'Gabriel Low', email: '' },
    { code: 'A018', name: 'Yong Jun', email: '' },
    { code: 'A019', name: 'Javier', email: '' },
    { code: 'A020', name: 'Zahar', email: '' },
    { code: 'N001', name: 'Cayden', email: '' },
    { code: 'N002', name: 'Joshua', email: '' },
    { code: 'N003', name: 'Hong Kai', email: '' },
    { code: 'N004', name: 'Jonathan', email: '' },
    { code: 'N005', name: 'Abriel', email: '' },
    { code: 'N006', name: 'Maximus', email: '' },
    { code: 'N007', name: 'Mikel', email: '' },
    { code: 'S001', name: 'Adrian', email: '' },
    { code: 'Y001', name: 'Merrill', email: '' },
    { code: 'Y002', name: 'Jon-Wy', email: '' },
    { code: 'Y003', name: 'Kaien', email: '' },
    { code: 'Y004', name: 'Rhys', email: '' },
    { code: 'Y005', name: 'Qays', email: '' },
    { code: 'Y006', name: 'Jalen', email: '' },
    { code: 'Y007', name: 'Ethan', email: '' },
    { code: 'Y008', name: 'Gerald', email: '' },
    { code: 'Y009', name: 'Kae Mann', email: '' },
    { code: 'Y010', name: 'Ruiye', email: '' },
    { code: 'Y011', name: 'Nathan', email: '' },
    { code: 'Y012', name: 'Dylan', email: '' },
    { code: 'Y013', name: 'Evan', email: '' },
    { code: 'Y014', name: 'Zaiver', email: '' },
    { code: 'Y015', name: 'Gabriel', email: '' },
    { code: 'Y016', name: 'Skyler', email: '' },
    { code: 'Y017', name: 'Asher Poon', email: '' },
    { code: 'Y018', name: 'Tristan', email: '' },
    { code: 'Y019', name: 'Alden', email: '' },
    { code: 'Y020', name: 'Ryan', email: '' },
    { code: 'Y021', name: 'Zachary', email: '' },
    { code: 'Y022', name: 'Russell', email: '' },
    { code: 'Y023', name: 'Elijah', email: '' },
    { code: 'Y024', name: 'Jordan', email: '' },
    { code: 'Y025', name: 'Darius', email: '' },
    { code: 'Y026', name: 'Lucas', email: '' },
    { code: 'Y027', name: 'Clarence', email: '' },
    { code: 'Y028', name: 'Ayden', email: '' },
    { code: 'Y029', name: 'Joshua', email: '' },
    { code: 'Y030', name: 'Jarrod', email: '' },
    { code: 'Y031', name: 'Z-Hean', email: '' },
    { code: 'Y032', name: 'Savva', email: '' },
    { code: 'Y033', name: 'Bransten', email: '' },
    { code: 'Y034', name: 'Jayven', email: '' },
    { code: 'Y035', name: 'Asher Sim', email: '' },
    { code: 'Y036', name: 'Raphael', email: '' },
    { code: 'Y037', name: 'Lennon', email: '' },
    { code: 'Y038', name: 'Jeroy', email: '' },
    { code: 'Y039', name: 'Kaysan', email: '' }
  ];

  const out = [];

  list.forEach(p => {
    if (findEmployee(p.code)) {
      out.push(p.code + ' : already registered (skipped)');
      return;
    }
    const pin  = String(Math.floor(100000 + Math.random() * 900000)); // 6 digits
    const salt = Utilities.getUuid();
    appendRowByHeader(SHEETS.EMPLOYEES, {
      employee_code: p.code.toUpperCase(), name: p.name, email: p.email || '',
      pin_salt: salt, pin_hash: hashPin(pin, salt), is_active: true
    });
    out.push(p.code + ' / ' + p.name + ' → PIN: ' + pin);
  });

  Logger.log('─── Issued PINs (visible only now — this screen won\'t show them again) ───\n' + out.join('\n'));
}

/** Reissues a PIN. Run this when someone forgets theirs. */
function resetPin() {
  const code = 'E001';   // ← change to the target employee code

  const t = readTable(SHEETS.EMPLOYEES);
  const idx = t.rows.findIndex(e =>
    String(e.employee_code).trim().toUpperCase() === code.trim().toUpperCase());
  if (idx < 0) return Logger.log('Not found: ' + code);

  const pin  = String(Math.floor(100000 + Math.random() * 900000));
  const salt = Utilities.getUuid();
  t.sheet.getRange(idx + 2, t.col.pin_salt + 1).setValue(salt);
  t.sheet.getRange(idx + 2, t.col.pin_hash + 1).setValue(hashPin(pin, salt));

  Logger.log(code + ' new PIN: ' + pin);
}

/**
 * Renames a player's employee_code in place — e.g. for a promotion between
 * categories, since the category is just the code's first letter (see
 * categoryForEmployee()). Updates the employees row AND every matching
 * devices row, so their existing PIN and device registration keep working
 * completely unchanged: no new PIN, no re-registering, nothing for the
 * player to do.
 *
 * Historical punch_events, punch_requests, corrections, and weekly_summary
 * rows are deliberately left under the old code — they're a record of
 * what was true at the time. A report spanning the rename date will show
 * the player split across both codes (old code before, new code after),
 * which is correct, not a bug. Going forward, the new code's first letter
 * decides which schedule category applies — nothing else to change.
 *
 * Run from the editor: renameEmployeeCode('Y015', 'A021').
 */
function renameEmployeeCode(oldCode, newCode) {
  const from = String(oldCode || '').trim().toUpperCase();
  const to = String(newCode || '').trim().toUpperCase();
  if (!from || !to) return Logger.log('Please provide both oldCode and newCode.');
  if (from === to) return Logger.log('oldCode and newCode are the same — nothing to do.');

  const emp = readTable(SHEETS.EMPLOYEES);
  const fromIdx = emp.rows.findIndex(e => String(e.employee_code).trim().toUpperCase() === from);
  if (fromIdx < 0) return Logger.log('Not found: ' + from);
  if (emp.rows.some(e => String(e.employee_code).trim().toUpperCase() === to)) {
    return Logger.log(to + ' is already in use — choose a different code.');
  }

  emp.sheet.getRange(fromIdx + 2, emp.col.employee_code + 1).setValue(to);

  const dev = readTable(SHEETS.DEVICES);
  let updatedDevices = 0;
  dev.rows.forEach((d, i) => {
    if (String(d.employee_code).trim().toUpperCase() === from) {
      dev.sheet.getRange(i + 2, dev.col.employee_code + 1).setValue(to);
      updatedDevices++;
    }
  });

  Logger.log(from + ' renamed to ' + to + '. Updated ' + updatedDevices + ' device registration(s) — ' +
             'their existing PIN and device registration still work, no re-registration needed. ' +
             'Historical punch_events/corrections/requests/weekly_summary rows remain under ' + from + '.');
}

/**
 * URGENT, run this now if punches are failing with a row-limit error.
 * Google Sheets caps each sheet's grid at however many rows it currently
 * has (appendRow() needs room past the last row to add a new one); a busy
 * punch_events sheet can fill that grid up over time. This grows the grid
 * to at least minRows without touching any existing data — safe to re-run.
 */
function expandSheetCapacity(sheetName, minRows) {
  const name = sheetName || SHEETS.EVENTS;
  const target = minRows || 1500;
  const sh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(name);
  if (!sh) return Logger.log('Sheet not found: ' + name);
  const current = sh.getMaxRows();
  if (current < target) sh.insertRowsAfter(current, target - current);
  Logger.log(name + ' now has ' + sh.getMaxRows() + ' rows (was ' + current + ').');
}

/** Deactivates a device. Run this when a device is lost or replaced. */
function deactivateDevices() {
  const code = 'E001';   // ← change to the target employee code

  const t = readTable(SHEETS.DEVICES);
  let n = 0;
  t.rows.forEach((d, i) => {
    if (String(d.employee_code).trim().toUpperCase() === code.trim().toUpperCase()
        && truthy(d.is_active)) {
      t.sheet.getRange(i + 2, t.col.is_active + 1).setValue(false);
      n++;
    }
  });
  Logger.log('Deactivated ' + n + ' device(s) for ' + code + '. Ask them to register again.');
}

/** Voids a punch (never physically deleted). Set event_id and run this. */
function voidEvent() {
  const eventId = '';          // ← paste the event_id here
  const reason  = 'Punch mistake';   // ← reason

  if (!eventId) return Logger.log('Please specify an event_id.');

  const t = readTable(SHEETS.EVENTS);
  const idx = t.rows.findIndex(r => String(r.event_id) === eventId);
  if (idx < 0) return Logger.log('Not found: ' + eventId);

  t.sheet.getRange(idx + 2, t.col.is_voided + 1).setValue(true);
  appendRowByHeader(SHEETS.CORRECTIONS, {
    correction_id: Utilities.getUuid(),
    original_event_id: eventId,
    employee_code: t.rows[idx].employee_code,
    field: 'is_voided',
    old_value: 'FALSE',
    new_value: 'TRUE',
    reason: reason,
    requested_by: Session.getActiveUser().getEmail(),
    approved_by: '',
    corrected_at: new Date()
  });
  Logger.log('Voided: ' + eventId);
}


/* ════════════════════════════════════════════
   8. Weekly summary (Mon–Sun)
   ════════════════════════════════════════════ */

/**
 * Sums last week's (Mon–Sun) worked hours per employee and writes one row per
 * employee to weekly_summary. Intended to be called by the time-driven
 * trigger set up in installWeeklyTrigger().
 *
 * How the aggregation works:
 *   Every non-voided punch_events row in range is grouped by (date, employee)
 *   into its raw events (type + time + location), then recomputeDayWorked()
 *   recalculates that day's hours from scratch against whatever is currently
 *   in the schedules sheet. Nothing here trusts the worked_hours /
 *   worked_minutes columns already sitting in punch_events, so a schedule
 *   correction made after the fact is reflected automatically the next time
 *   this runs — just re-run it (safe: existing rows for the week are
 *   replaced, never duplicated).
 */
function buildWeeklySummary() {
  resetSheetCache();    // avoid a warm execution context serving another run's stale sheet reads
  resetScheduleCache(); // avoid a warm execution context serving another run's stale schedule reads
  const today = businessDate(new Date());
  const thisMonday = mondayOfWeek(today);
  const weekStart = addDays(thisMonday, -7); // last week's Monday
  const weekEnd = addDays(thisMonday, -1);   // last week's Sunday

  const t = readHeader(SHEETS.EVENTS);
  const lastRow = t.sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('punch_events has no data.');
    return;
  }

  const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();

  // Group raw events by (date, employee) so each day's hours can be
  // recomputed live from the current schedules sheet.
  const eventsByDayEmployee = {}; // 'date|code' -> [{type, punched_at, practice_loc_id}]
  const employeeNames = {};       // employee_code -> name

  values.forEach(r => {
    if (truthy(r[t.col.is_voided])) return;
    const bDate = normalizeDateStr(r[t.col.business_date]);
    if (bDate < weekStart || bDate > weekEnd) return;

    const code = String(r[t.col.employee_code]).trim();
    if (!code) return;

    employeeNames[code] = String(r[t.col.employee_name]);
    const key = bDate + '|' + code;
    (eventsByDayEmployee[key] = eventsByDayEmployee[key] || []).push({
      type: String(r[t.col.punch_type]),
      punched_at: new Date(r[t.col.punched_at]),
      practice_loc_id: String(r[t.col.practice_loc_id] || '')
    });
  });

  const totals = {};
  Object.keys(eventsByDayEmployee).forEach(key => {
    const sep = key.indexOf('|');
    const bDate = key.slice(0, sep);
    const code = key.slice(sep + 1);
    const worked = recomputeDayWorked(code, bDate, eventsByDayEmployee[key]);
    if (!totals[code]) totals[code] = { name: employeeNames[code], hours: 0, minutes: 0 };
    totals[code].hours += worked.hours;
    totals[code].minutes += worked.minutes;
  });

  // Remove any rows already written for this week before appending fresh ones,
  // so a duplicate trigger firing or a manual re-run never doubles up the totals.
  removeWeeklySummaryRows(weekStart);

  const now = new Date();
  const codes = Object.keys(totals);
  codes.forEach(code => {
    appendRowByHeader(SHEETS.WEEKLY_SUMMARY, {
      week_start: weekStart,
      week_end: weekEnd,
      employee_code: code,
      employee_name: totals[code].name,
      worked_hours: Math.round(totals[code].hours * 100) / 100,
      worked_minutes: totals[code].minutes,
      generated_at: now
    });
  });

  Logger.log('Wrote the ' + weekStart + ' to ' + weekEnd + ' weekly summary for ' + codes.length + ' employee(s) to weekly_summary.');
}

/** Deletes any existing weekly_summary rows for the given week_start, so buildWeeklySummary() can be safely re-run. */
function removeWeeklySummaryRows(weekStart) {
  const t = readHeader(SHEETS.WEEKLY_SUMMARY);
  const lastRow = t.sheet.getLastRow();
  if (lastRow < 2) return;

  const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();
  // Delete from the bottom up so row indices stay valid as rows are removed.
  for (let i = values.length - 1; i >= 0; i--) {
    if (normalizeDateStr(values[i][t.col.week_start]) === weekStart) {
      t.sheet.deleteRow(i + 2);
    }
  }
}

/**
 * Sets up a trigger that automatically runs buildWeeklySummary() every
 * Monday at 3am (CONFIG.TZ). Run this once, initially. Any existing trigger
 * with the same handler is deleted first, so running this again never
 * creates a duplicate.
 */
function installWeeklyTrigger() {
  ScriptApp.getProjectTriggers().forEach(tr => {
    if (tr.getHandlerFunction() === 'buildWeeklySummary') ScriptApp.deleteTrigger(tr);
  });

  ScriptApp.newTrigger('buildWeeklySummary')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(3)
    .inTimezone(CONFIG.TZ)
    .create();

  Logger.log('buildWeeklySummary() will now run automatically every Monday at 3am (' + CONFIG.TZ + ').');
}


/* ════════════════════════════════════════════
   8b. punch_events archival (keeps the live sheet from growing forever)
   ════════════════════════════════════════════ */

/**
 * Moves every punch_events row from before the current month into
 * punch_events_archive, then rewrites punch_events to hold only what's
 * left — this is what keeps the live sheet's row count (and therefore its
 * Google Sheets row-limit headroom) bounded to roughly one month's worth
 * (~1200 rows at current volume) instead of growing without bound. This
 * has to match the monthly cadence it's installed at (installArchiveTrigger()):
 * archiving by a fixed "6 months ago" cutoff on a monthly trigger would let
 * the live sheet grow toward 6 months of rows before the cutoff ever
 * caught up to it, which is what originally motivated this fix. Nothing is
 * deleted: archived rows are still readable by opening punch_events_archive
 * directly, or through handleReport()/buildAttendanceReportData() — see
 * readEventRowsInRange() — which read into the archive automatically for a
 * date range reaching back before the current month. The weekly-summary,
 * correction, and request tools still only ever read punch_events, since
 * they only ever deal with recent/current dates. Always called by
 * monthlyMaintenance() before archiving runs, so last month's standalone
 * report snapshot (generateMonthEndReport()) is captured first. Safe to
 * run by hand too.
 */
function archiveOldPunchEvents() {
  const now = new Date();
  const cutoff = new Date(now.getFullYear(), now.getMonth(), 1); // the 1st of the current month
  const cutoffStr = Utilities.formatDate(cutoff, CONFIG.TZ, 'yyyy-MM-dd');

  const t = readHeader(SHEETS.EVENTS);
  const lastRow = t.sheet.getLastRow();
  if (lastRow < 2) return Logger.log('punch_events has no data — nothing to archive.');

  const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();
  const keep = [];
  const toArchive = [];
  values.forEach(r => {
    const bDate = normalizeDateStr(r[t.col.business_date]);
    (bDate && bDate < cutoffStr ? toArchive : keep).push(r);
  });

  if (!toArchive.length) {
    return Logger.log('Nothing older than ' + cutoffStr + ' — nothing to archive.');
  }

  const archiveSheet = sheet(SHEETS.EVENTS_ARCHIVE);
  const archiveLastRow = archiveSheet.getLastRow();
  archiveSheet.getRange(archiveLastRow + 1, 1, toArchive.length, t.headers.length).setValues(toArchive);

  t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).clearContent();
  if (keep.length) {
    t.sheet.getRange(2, 1, keep.length, t.headers.length).setValues(keep);
  }

  const minRows = keep.length + 1 + 3000; // header + what's left + headroom until the next run
  if (t.sheet.getMaxRows() < minRows) t.sheet.insertRowsAfter(t.sheet.getMaxRows(), minRows - t.sheet.getMaxRows());

  Logger.log('Archived ' + toArchive.length + ' row(s) older than ' + cutoffStr + '. ' +
             'punch_events now has ' + keep.length + ' data row(s), grid capacity ' + t.sheet.getMaxRows() + '.');
}

/**
 * Everything that needs to happen on the 1st of each month, in order:
 * first snapshot last month into its own permanent report sheet
 * (generateMonthEndReport()), then archive last month's raw punches out of
 * punch_events (archiveOldPunchEvents()). This ordering is a belt-and-
 * suspenders safeguard, not a hard requirement — buildAttendanceReportData()
 * can read punch_events_archive too (see readEventRowsInRange()), so
 * running these the other way around would still produce a correct
 * report. installArchiveTrigger() points its monthly trigger at this
 * function.
 */
function monthlyMaintenance() {
  resetSheetCache();    // avoid a warm execution context serving another run's stale sheet reads
  resetScheduleCache(); // avoid a warm execution context serving another run's stale schedule reads
  generateMonthEndReport();
  archiveOldPunchEvents();
}

/**
 * Sets up a trigger that automatically runs monthlyMaintenance() on the
 * 1st of every month at 3am (CONFIG.TZ). Run this once, initially — and
 * again after any update that changes what monthlyMaintenance() does,
 * since an existing trigger just keeps calling the same handler function
 * name forever otherwise. Any existing trigger pointed at
 * monthlyMaintenance() or the older archiveOldPunchEvents() (from before
 * the month-end report was added) is deleted first, so running this again
 * never creates a duplicate and always ends up targeting the current
 * function.
 */
function installArchiveTrigger() {
  ScriptApp.getProjectTriggers().forEach(tr => {
    const fn = tr.getHandlerFunction();
    if (fn === 'monthlyMaintenance' || fn === 'archiveOldPunchEvents') ScriptApp.deleteTrigger(tr);
  });

  ScriptApp.newTrigger('monthlyMaintenance')
    .timeBased()
    .onMonthDay(1)
    .atHour(3)
    .inTimezone(CONFIG.TZ)
    .create();

  Logger.log('monthlyMaintenance() (month-end report + archive) will now run automatically on the 1st of every month at 3am (' + CONFIG.TZ + ').');
}


/* ════════════════════════════════════════════
   9. Attendance report (admin, password-protected)
   ════════════════════════════════════════════ */

/**
 * Sets (or changes) the shared admin password. This gates BOTH report.html
 * (viewing every employee's hours) and schedule.html (bulk-adding rows to
 * the schedules sheet). Treat it like any other shared admin credential.
 * Edit the password below, then run this function once.
 */
function setReportPassword() {
  const password = 'CHANGE_ME';   // ← set the report password here, then run this once

  PropertiesService.getScriptProperties().setProperty('REPORT_PASSWORD', password);
  Logger.log('Report password has been set.');
}

function checkReportPassword(pw) {
  const expected = PropertiesService.getScriptProperties().getProperty('REPORT_PASSWORD') || '';
  return !!expected && String(pw || '') === expected;
}

/**
 * The "what's new" notice shown on the punch screen (index.html) after an
 * update. Stored as script properties rather than a sheet since it's a
 * single piece of text, not tabular data. updated_at changes every time the
 * message is saved (even to the same text) — index.html compares it against
 * the last one it showed (kept in localStorage) to decide whether to show
 * the notice again, so re-saving the same wording still re-surfaces it.
 */
function getAppNotice() {
  const props = PropertiesService.getScriptProperties();
  return {
    message: props.getProperty('APP_NOTICE_MESSAGE') || '',
    updated_at: props.getProperty('APP_NOTICE_UPDATED_AT') || ''
  };
}

/** Saves the update notice shown to players. Requires the shared admin password (see notice.html). */
function handleSetNotice(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const message = String(req.message || '').trim();
  const props = PropertiesService.getScriptProperties();
  const updatedAt = new Date().toISOString();
  props.setProperty('APP_NOTICE_MESSAGE', message);
  props.setProperty('APP_NOTICE_UPDATED_AT', updatedAt);

  return { ok: true, message: message, updated_at: updatedAt };
}

/** Returns the current update notice, for notice.html to pre-fill its textbox. Requires the admin password. */
function handleGetNotice(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }
  const notice = getAppNotice();
  return { ok: true, message: notice.message, updated_at: notice.updated_at };
}

/**
 * Returns raw punch_events row values covering [startDate, endDate]. Reads
 * punch_events itself, and — only when the range reaches back before the
 * start of the current month — also punch_events_archive, since that's
 * where archiveOldPunchEvents() moves everything older each month (see its
 * docs). Both sheets share identical columns, so the same col map applies
 * to every returned row regardless of which sheet it came from. Report
 * generation is the only place this is used; the live punch/state/
 * correction/request flows never need anything but the current month.
 */
function readEventRowsInRange(startDate) {
  const t = readHeader(SHEETS.EVENTS);
  const lastRow = t.sheet.getLastRow();
  let values = lastRow >= 2 ? t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues() : [];

  const now = new Date();
  const monthStart = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), 1), CONFIG.TZ, 'yyyy-MM-dd');
  if (startDate < monthStart) {
    // The archive sheet may not exist yet (setup() not re-run since it was
    // added) — then there's simply nothing archived to read. Its columns are
    // mapped by header name onto punch_events' layout rather than assumed
    // identical, so a column added to one sheet but not the other can't
    // shift values or push the read past the archive's last column.
    const archiveSheet = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(SHEETS.EVENTS_ARCHIVE);
    const archiveLastRow = archiveSheet ? archiveSheet.getLastRow() : 0;
    const archiveLastCol = archiveSheet ? archiveSheet.getLastColumn() : 0;
    if (archiveLastRow >= 2 && archiveLastCol >= 1) {
      const archiveHeaders = archiveSheet.getRange(1, 1, 1, archiveLastCol).getValues()[0].map(h => String(h).trim());
      const srcIdx = t.headers.map(h => archiveHeaders.indexOf(String(h).trim()));
      const archiveValues = archiveSheet.getRange(2, 1, archiveLastRow - 1, archiveLastCol).getValues()
        .map(r => srcIdx.map(i => (i === -1 ? '' : r[i])));
      values = archiveValues.concat(values);
    }
  }

  return { col: t.col, values: values };
}

/**
 * Returns the filter options (employees) for the report screen's dropdowns.
 * Requires the report password — this is the only data report.html can see
 * before authenticating.
 */
function handleReportMeta(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const employees = readTable(SHEETS.EMPLOYEES).rows
    .filter(r => truthy(r.is_active))
    .map(r => ({ code: String(r.employee_code), name: String(r.name) }));

  return { ok: true, employees: employees };
}

/**
 * Builds the attendance report for a date range and writes it to the
 * "report" sheet, overwriting whatever was there before. The date range
 * can reach back further than the current month — events are read via
 * readEventRowsInRange(), which also pulls from punch_events_archive when
 * needed, so a month already swept out of punch_events by
 * archiveOldPunchEvents() can still be reported on (just not edited — the
 * correction/request tools don't reach into the archive). Filters:
 *   - employee_codes    : array of specific employee codes to include.
 *   - employee_prefixes : array of single letters (e.g. 'E'); every employee
 *                         whose code starts with one of them is included.
 * A row matches if it's in employee_codes OR its prefix is in
 * employee_prefixes; if both arrays are empty, every employee is included.
 *
 * Every active, registered employee matching the filter gets a row, even
 * one with zero punches in the whole range — a player who never checked in
 * shows up as 0 hours / 0% rather than being silently omitted.
 *
 * Layout: one row per employee, one column per *session* in the range, plus
 * Total Hours / Practices Held / Practices Attended / Attendance Rate
 * columns. Every session column and Total Hours are formatted to always
 * show 2 decimal places (e.g. "3.00"), since that's precise enough to
 * distinguish individual minutes.
 *
 * A date with no practice scheduled at all (across the categories implied
 * by the employee filter — see distinctSessionStarts()) gets no column at
 * all; it's simply left out of the report rather than showing as a
 * misleading all-zero day.
 *
 * Otherwise a date normally gets one column, labeled with just the date.
 * But if distinctSessionStarts() finds 2+ distinct scheduled_start times on
 * that date — e.g. a morning and an evening practice — it becomes multiple
 * columns instead, labeled "yyyy-MM-dd(1)", "yyyy-MM-dd(2)", etc. in
 * start-time order. splitBySession() assigns each punch to a column by the
 * ORDER of that employee's Check Ins that day, not by time of day: their
 * 1st Check In (and everything up to their 2nd) is session 1, their 2nd
 * Check In is session 2, and so on. This keeps a double-practice day from
 * having one session's hours silently swallowed into the other's schedule
 * window, which is what happened when the whole day shared a single
 * schedule for clipping.
 *   - Total Hours   : for each session column, that session's own punches
 *                     (see splitBySession() above) are clipped against that
 *                     session's own schedule row — via findSchedule() /
 *                     computeDayWorked(), never the worked_hours snapshot
 *                     stored on the row itself — so a schedule correction
 *                     made after the fact is reflected the next time the
 *                     report is generated. A column only shows hours if the
 *                     employee has at least one non-voided punch in that
 *                     session.
 *   - Practices Held    : count-based, not hours-based. For every session
 *                     column, findSchedule() (same employee/location
 *                     priority rules as the live worked-hours calculation,
 *                     anchored to that session's own start time) checks
 *                     whether an actual practice was scheduled for that
 *                     employee in that session (schedule.matched — the
 *                     CONFIG fallback used when nothing matches does NOT
 *                     count as a scheduled practice). This is that count —
 *                     how many sessions this employee had scheduled across
 *                     the whole range.
 *   - Practices Attended: how many of those Practices Held sessions the
 *                     employee actually has a punch in — arriving late or
 *                     leaving early doesn't reduce it, only being fully
 *                     absent from a scheduled session does.
 *   - Attendance Rate: Practices Attended / Practices Held, as a
 *                     percentage (blank if Practices Held is 0).
 */
function handleReport(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const startDate = String(req.start_date || '').trim();
  const endDate = String(req.end_date || '').trim();
  if (!startDate || !endDate || startDate > endDate) {
    return { ok: false, error: 'BAD_RANGE', message: 'Please select a valid date range.' };
  }
  const dayCount = Math.round(
    (Utilities.parseDate(endDate, CONFIG.TZ, 'yyyy-MM-dd') - Utilities.parseDate(startDate, CONFIG.TZ, 'yyyy-MM-dd'))
    / 86400000) + 1;
  if (dayCount > 366) {
    return { ok: false, error: 'RANGE_TOO_LARGE', message: 'Please select a range of 366 days or fewer.' };
  }

  // Employees can be picked individually (employee_codes) and/or by the
  // first letter of their code (employee_prefixes, e.g. 'E' for E001/E002/...).
  // A row matches if either list includes it; if both lists are empty, every
  // employee matches (the "all employees" default).
  const empCodesFilter = (Array.isArray(req.employee_codes) ? req.employee_codes : [])
    .map(c => String(c).trim().toUpperCase()).filter(Boolean);
  const empPrefixFilter = (Array.isArray(req.employee_prefixes) ? req.employee_prefixes : [])
    .map(c => String(c).trim().toUpperCase()).filter(Boolean);

  const report = buildAttendanceReportData(startDate, endDate, empCodesFilter, empPrefixFilter);
  if (!report.dataRows.length) {
    return { ok: false, error: 'NO_DATA', message: 'No matching players were found for this filter.' };
  }
  // Dates with no schedule row are dropped (see above), so with no schedule
  // at all in the range the "report" would be every player at 0 — say why
  // instead of overwriting the report sheet with that.
  if (!report.columnCount) {
    return { ok: false, error: 'NO_SCHEDULE',
             message: 'No practices are scheduled in this date range for the selected players. Add them on the Add schedule page first.' };
  }

  const empDescParts = [];
  if (empCodesFilter.length) empDescParts.push(empCodesFilter.join(', '));
  if (empPrefixFilter.length) empDescParts.push(empPrefixFilter.map(p => p + '*').join(', '));
  const empDesc = empDescParts.length ? empDescParts.join(' + ') : 'All employees';

  const title = 'Attendance Report — ' + empDesc + ' — ' + startDate + ' to ' + endDate +
                ' (generated ' + Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd HH:mm') + ')';
  const sh = writeReportSheet('report', title, report);

  return {
    ok: true,
    sheet_url: SpreadsheetApp.openById(CONFIG.SHEET_ID).getUrl() + '#gid=' + sh.getSheetId(),
    employee_count: report.dataRows.length,
    date_count: report.dateCount
  };
}

/**
 * The actual report computation, shared by handleReport() (ad-hoc, written
 * to the "report" sheet that gets overwritten every time) and
 * generateMonthEndReport() (automatic, written to its own permanent
 * "report_YYYY-MM" sheet — see writeReportSheet()). Reads raw events via
 * readEventRowsInRange(), which transparently reaches into
 * punch_events_archive when the range goes back further than the current
 * month, so a report can still be generated for a month that's already
 * been archived.
 *
 * empCodesFilter/empPrefixFilter: see handleReport()'s own docstring for
 * how they combine; pass both as [] for "every active employee".
 *
 * Returns { headerRow, dataRows, columnCount, dateCount } — see
 * handleReport()'s docstring for what the columns/Total Hours/Attendance
 * Rate mean.
 */
function buildAttendanceReportData(startDate, endDate, empCodesFilter, empPrefixFilter) {
  const hasEmpFilter = empCodesFilter.length > 0 || empPrefixFilter.length > 0;

  function employeeMatches(code) {
    if (!hasEmpFilter) return true;
    const upper = code.toUpperCase();
    return empCodesFilter.indexOf(upper) !== -1 || empPrefixFilter.indexOf(upper.charAt(0)) !== -1;
  }

  const dates = [];
  for (let d = startDate; d <= endDate; d = addDays(d, 1)) dates.push(d);

  // Which categories' schedule sheets can possibly contain a relevant date/
  // session — with no employee filter, every category; with a filter, only
  // the categories it could actually match. Used to decide which dates have
  // a practice scheduled at all (see Pass 2 below).
  const categories = !hasEmpFilter
    ? SCHEDULE_CATEGORIES.slice()
    : Array.from(new Set(
        SCHEDULE_CATEGORIES.filter(cat =>
          empPrefixFilter.indexOf(cat) !== -1 ||
          empCodesFilter.some(c => c.charAt(0) === cat))
      ));

  // Pass 1: collect every non-voided event in range, grouped by (date, employee),
  // regardless of the location filter — pairing Check In / Leave Early correctly
  // requires seeing the whole day.
  const eventsByDayEmployee = {}; // 'date|code' -> [{type, punched_at, practice_loc_id}]
  const employeeNames = {};       // employee_code -> name

  const evt = readEventRowsInRange(startDate);
  evt.values.forEach(r => {
    if (truthy(r[evt.col.is_voided])) return;

    const bDate = normalizeDateStr(r[evt.col.business_date]);
    if (bDate < startDate || bDate > endDate) return;

    const code = String(r[evt.col.employee_code]).trim();
    if (!code) return;

    employeeNames[code] = String(r[evt.col.employee_name]);
    const key = bDate + '|' + code;
    (eventsByDayEmployee[key] = eventsByDayEmployee[key] || []).push({
      type: String(r[evt.col.punch_type]),
      punched_at: new Date(r[evt.col.punched_at]),
      practice_loc_id: String(r[evt.col.practice_loc_id] || '')
    });
  });

  // Pass 2: build the column list — one per date normally, or one per
  // session (see distinctSessionStarts()) on a date with 2+ practices. A
  // date with no scheduled practice at all for these categories is dropped
  // entirely — an unscheduled day has no business appearing in the report.
  const columns = []; // [{label, date, sessionStart}] — sessionStart is null for a single-session date
  dates.forEach(d => {
    const starts = distinctSessionStarts(d, categories);
    if (starts.length === 0) return;
    if (starts.length === 1) {
      columns.push({ label: d, date: d, sessionStart: null });
    } else {
      starts.forEach((s, i) => columns.push({ label: d + '(' + (i + 1) + ')', date: d, sessionStart: s }));
    }
  });

  // Pass 3: recompute hours + attendance per (column, employee), from that
  // column's own slice of the day's events.
  const perEmployeeCol = {}; // employee_code -> { column_label -> worked_hours }
  const colIncluded = {};    // 'column_label|code' -> true

  Object.keys(eventsByDayEmployee).forEach(key => {
    const sep = key.indexOf('|');
    const d = key.slice(0, sep);
    const code = key.slice(sep + 1);
    if (!employeeMatches(code)) return;
    const dayEvents = eventsByDayEmployee[key];
    if (!perEmployeeCol[code]) perEmployeeCol[code] = {};

    const starts = distinctSessionStarts(d, categories);
    if (starts.length === 0) return; // no practice scheduled that day — dropped from columns, so skip
    if (starts.length === 1) {
      const worked = recomputeDayWorked(code, d, dayEvents);
      perEmployeeCol[code][d] = isNum(worked.hours) ? Number(worked.hours) : 0;
      colIncluded[d + '|' + code] = true;
    } else {
      const buckets = splitBySession(dayEvents, starts, d, distinctSessionEnds(d, categories, starts));
      buckets.forEach((bucketEvents, i) => {
        if (!bucketEvents.length) return;
        const label = d + '(' + (i + 1) + ')';
        const sessionStart = parseDateTime(d, starts[i]);
        const schedule = findSchedule(d, code, '', sessionStart);
        // No real schedule for this employee in this session — don't credit
        // the CONFIG fallback's hours (see recomputeDayWorked()'s docs for why).
        const worked = schedule.matched ? computeDayWorked(schedule, d, bucketEvents) : { hours: 0, minutes: 0 };
        perEmployeeCol[code][label] = isNum(worked.hours) ? Number(worked.hours) : 0;
        colIncluded[label + '|' + code] = true;
      });
    }
  });

  // Every active, registered employee matching the filter appears in the
  // report even with zero punches, so a player who never showed up still
  // shows as absent (0 hours, 0% attendance) instead of being left out.
  readTable(SHEETS.EMPLOYEES).rows
    .filter(r => truthy(r.is_active))
    .forEach(r => {
      const code = String(r.employee_code || '').trim();
      if (!code || !employeeMatches(code)) return;
      employeeNames[code] = String(r.name);
      if (!perEmployeeCol[code]) perEmployeeCol[code] = {};
    });

  const employeeCodes = Object.keys(perEmployeeCol).sort();

  const headerRow = ['Employee'].concat(columns.map(c => c.label),
    ['Total Hours', 'Practices Held', 'Practices Attended', 'Attendance Rate']);
  const dataRows = employeeCodes.map(code => {
    let totalActual = 0;
    let scheduledCount = 0;
    let attendedCount = 0;
    const cells = columns.map(c => {
      const hrs = (perEmployeeCol[code] && perEmployeeCol[code][c.label]) || 0;
      totalActual += hrs;

      const sched = c.sessionStart
        ? findSchedule(c.date, code, '', parseDateTime(c.date, c.sessionStart))
        : findSchedule(c.date, code, '');
      if (sched && sched.matched) {
        scheduledCount++;
        if (colIncluded[c.label + '|' + code]) attendedCount++;
      }
      return hrs;
    });
    const rate = scheduledCount > 0 ? Math.round((attendedCount / scheduledCount) * 1000) / 10 + '%' : '';
    return [employeeNames[code] || code].concat(
      cells,
      [Math.round(totalActual * 100) / 100, scheduledCount, attendedCount, rate]
    );
  });

  return { headerRow: headerRow, dataRows: dataRows, columnCount: columns.length, dateCount: dates.length };
}

/**
 * Writes a built report ({headerRow, dataRows, columnCount}, from
 * buildAttendanceReportData()) into the given sheet, clearing it first —
 * creates the sheet if it doesn't already exist. Same layout/number
 * formatting handleReport() has always used.
 */
function writeReportSheet(sheetName, title, report) {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  let sh = ss.getSheetByName(sheetName);
  if (!sh) sh = ss.insertSheet(sheetName);
  sh.clear();

  sh.getRange(1, 1).setValue(title);
  sh.getRange(2, 1, 1, report.headerRow.length).setValues([report.headerRow]);
  sh.getRange(2, 1, 1, report.headerRow.length).setFontWeight('bold');
  if (report.dataRows.length) {
    sh.getRange(3, 1, report.dataRows.length, report.headerRow.length).setValues(report.dataRows);
    // Force every session column plus Total Hours to always show 2 decimal
    // places (e.g. "3.00" instead of "3"), so partial-hour/minute detail
    // is visible even for whole-hour totals.
    const hourColumns = report.columnCount + 1; // each session column + Total Hours
    sh.getRange(3, 2, report.dataRows.length, hourColumns).setNumberFormat('0.00');
  }
  sh.setFrozenRows(2);
  return sh;
}

/**
 * Automatically generates a full attendance report (every active player,
 * no filters) for the month that just ended, and saves it to its own
 * permanent sheet named "report_YYYY-MM" — unlike the "report" sheet,
 * which handleReport() overwrites every time an admin runs an ad-hoc
 * report, this sheet is never overwritten, so each month's snapshot stays
 * available even after that month's raw punches get archived out of
 * punch_events. Called by monthlyMaintenance(), before
 * archiveOldPunchEvents() — see installArchiveTrigger().
 */
function generateMonthEndReport() {
  const now = new Date();
  const thisMonthStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const lastMonthEnd = new Date(thisMonthStart.getTime() - 86400000);
  const lastMonthStart = new Date(lastMonthEnd.getFullYear(), lastMonthEnd.getMonth(), 1);

  const startDate = Utilities.formatDate(lastMonthStart, CONFIG.TZ, 'yyyy-MM-dd');
  const endDate = Utilities.formatDate(lastMonthEnd, CONFIG.TZ, 'yyyy-MM-dd');
  const monthLabel = Utilities.formatDate(lastMonthStart, CONFIG.TZ, 'yyyy-MM');

  const report = buildAttendanceReportData(startDate, endDate, [], []);
  if (!report.dataRows.length) {
    Logger.log('No data for ' + monthLabel + ' — month-end report skipped.');
    return;
  }

  const title = 'Attendance Report — All employees — ' + startDate + ' to ' + endDate +
                ' (month-end, generated ' + Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd HH:mm') + ')';
  writeReportSheet('report_' + monthLabel, title, report);

  Logger.log('Month-end report for ' + monthLabel + ' saved to sheet "report_' + monthLabel + '".');
}


/* ════════════════════════════════════════════
   10. Bulk schedule entry (admin, password-protected)
   ════════════════════════════════════════════ */

/**
 * Returns the practice-location dropdown options, and the category list
 * (National A / Sparring / National Service / NYDS), for schedule.html.
 * Requires the shared admin password (same one as report.html).
 */
function handleScheduleMeta(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const locations = readTable(SHEETS.LOCATIONS).rows
    .filter(r => truthy(r.is_active))
    .map(r => ({ id: String(r.loc_id), label: String(r.name) + ' (' + String(r.type) + ')' }));

  const categories = SCHEDULE_CATEGORIES.map(id => ({ id: id, label: SCHEDULE_CATEGORY_LABELS[id] }));

  return { ok: true, locations: locations, categories: categories };
}

/**
 * Adds one row to the chosen category's schedule sheet (schedule_A/S/N/Y —
 * see SCHEDULE_CATEGORY_LABELS) for every matching date, all sharing the
 * same start time / hours / location / employee / note. Meant for the
 * common case where practice happens at the same time and place for weeks
 * at a stretch, so the admin doesn't have to type one row per date. Dates
 * come from two optional, combinable sources — at least one must produce a
 * date:
 *   - A recurring pattern: start_date + end_date + weekdays (0=Sun..6=Sat).
 *     All three are required together if any of them is given.
 *   - Individually picked dates: the dates array ('yyyy-MM-dd' strings),
 *     for one-off days that don't fit a weekly pattern.
 * The two sources are merged and de-duplicated, so a recurring pattern and a
 * few extra individual dates can be submitted in the same request.
 *
 * employee_code and practice_loc_id are optional, same as manual entry:
 * blank employee_code = everyone in this category, blank practice_loc_id =
 * any location.
 *
 * After adding the rows, that category's sheet is re-sorted by date and
 * time (sortScheduleSheetByName()) so it stays in chronological order.
 */
function handleAddSchedule(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const category = String(req.category || '').trim().toUpperCase();
  if (SCHEDULE_CATEGORIES.indexOf(category) === -1) {
    return { ok: false, error: 'BAD_CATEGORY', message: 'Please choose a category.' };
  }

  const startDate = String(req.start_date || '').trim();
  const endDate = String(req.end_date || '').trim();
  const weekdays = (Array.isArray(req.weekdays) ? req.weekdays : []).map(Number);
  const individualDates = (Array.isArray(req.dates) ? req.dates : [])
    .map(d => String(d).trim()).filter(Boolean);

  const rangeDates = [];
  const wantsRange = startDate || endDate || weekdays.length;
  if (wantsRange) {
    if (!startDate || !endDate || startDate > endDate) {
      return { ok: false, error: 'BAD_RANGE', message: 'Please select a valid date range.' };
    }
    if (!weekdays.length) {
      return { ok: false, error: 'NO_WEEKDAYS', message: 'Please select at least one day of the week.' };
    }
    for (let d = startDate; d <= endDate; d = addDays(d, 1)) {
      const dow = Utilities.parseDate(d, CONFIG.TZ, 'yyyy-MM-dd').getDay(); // 0=Sun..6=Sat, same convention as mondayOfWeek()
      if (weekdays.indexOf(dow) !== -1) rangeDates.push(d);
      if (rangeDates.length > 366) {
        return { ok: false, error: 'RANGE_TOO_LARGE', message: 'That range is too large — please narrow it down.' };
      }
    }
  }

  const dates = Array.from(new Set(rangeDates.concat(individualDates))).sort();
  if (!dates.length) {
    return { ok: false, error: 'NO_DATES', message: 'Please add at least one date — individually, or via a date range and weekdays.' };
  }
  if (dates.length > 366) {
    return { ok: false, error: 'RANGE_TOO_LARGE', message: 'That’s too many dates at once — please narrow it down.' };
  }

  const scheduledStart = String(req.scheduled_start || '').trim();
  const scheduledHours = Number(req.scheduled_hours);
  if (!scheduledStart || !isNum(scheduledHours) || scheduledHours <= 0) {
    return { ok: false, error: 'BAD_SCHEDULE', message: 'Please enter a valid start time and number of hours.' };
  }

  const employeeCode = String(req.employee_code || '').trim().toUpperCase();
  const practiceLocId = String(req.practice_loc_id || '').trim();
  const note = String(req.note || '').trim();
  const sheetName = scheduleSheetName(category);

  dates.forEach(d => {
    appendRowByHeader(sheetName, {
      business_date: d,
      employee_code: employeeCode,
      practice_loc_id: practiceLocId,
      scheduled_start: scheduledStart,
      scheduled_hours: scheduledHours,
      note: note
    });
  });

  sortScheduleSheetByName(sheetName);

  return { ok: true, added: dates.length };
}

/** Re-sorts every category's schedule sheet by date without adding anything, for cleaning up rows added by hand. */
function handleSortSchedule(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }
  SCHEDULE_CATEGORIES.forEach(cat => sortScheduleSheetByName(scheduleSheetName(cat)));
  return { ok: true };
}

/**
 * Sorts every row in the given schedule sheet by business_date, then by
 * scheduled_start within the same date, earliest first. Also normalizes
 * both to a consistent text format while sorting — some rows were typed
 * inconsistently (e.g. "2026-8-23" instead of "2026-08-23", or "9:30"
 * instead of "09:30"), which sorts wrong as plain text even though the
 * values are the same. Safe to run any time; it only reorders rows and
 * rewrites the business_date/scheduled_start columns, nothing else changes.
 */
function sortScheduleSheetByName(sheetName) {
  const t = readTable(sheetName);
  if (!t.rows.length) return;

  const rows = t.rows.map(r => {
    const copy = Object.assign({}, r);
    copy.business_date = normalizeDateStr(r.business_date);
    copy.scheduled_start = padTimeStr(r.scheduled_start);
    return copy;
  });
  rows.sort((a, b) => {
    if (a.business_date !== b.business_date) return a.business_date < b.business_date ? -1 : 1;
    if (a.scheduled_start !== b.scheduled_start) return a.scheduled_start < b.scheduled_start ? -1 : 1;
    return 0;
  });

  const values = rows.map(r => t.headers.map(h => {
    const key = String(h).trim();
    return r[key] !== undefined ? r[key] : '';
  }));
  t.sheet.getRange(2, 1, values.length, t.headers.length).setValues(values);
}

/* ════════════════════════════════════════════
   11. Punch correction (admin, password-protected)
   ════════════════════════════════════════════ */

/**
 * Returns the practice-location dropdown options for correction.html.
 * Requires the shared admin password (same one as report.html/schedule.html).
 */
function handleCorrectionMeta(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const locations = readTable(SHEETS.LOCATIONS).rows
    .filter(r => truthy(r.is_active))
    .map(r => ({ id: String(r.loc_id), label: String(r.name) + ' (' + String(r.type) + ')' }));

  return { ok: true, locations: locations };
}

/**
 * Looks up one employee's punches on one business date — voided ones
 * included (marked as such), so the admin can see the full picture before
 * deciding what to fix. This is the search step: the admin picks one result
 * to edit or void, or finds nothing and uses "add a missing punch" instead.
 */
function handleFindEvents(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const code = String(req.employee_code || '').trim().toUpperCase();
  const bDate = String(req.business_date || '').trim();
  if (!code) return { ok: false, error: 'BAD_REQUEST', message: 'Please enter a player code.' };
  if (!bDate) return { ok: false, error: 'BAD_REQUEST', message: 'Please choose a date.' };

  const emp = findEmployee(code);
  if (!emp) return { ok: false, error: 'NOT_FOUND', message: 'That player code is not registered.' };

  const t = readHeader(SHEETS.EVENTS);
  const lastRow = t.sheet.getLastRow();
  const events = [];
  if (lastRow >= 2) {
    const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();
    values.forEach(r => {
      if (String(r[t.col.employee_code]).trim().toUpperCase() !== code) return;
      if (normalizeDateStr(r[t.col.business_date]) !== bDate) return;
      events.push({
        event_id: String(r[t.col.event_id]),
        punch_type: String(r[t.col.punch_type]),
        punched_at: new Date(r[t.col.punched_at]).toISOString(),
        practice_loc_id: String(r[t.col.practice_loc_id] || ''),
        practice_loc_name: String(r[t.col.practice_loc_name] || ''),
        geo_status: String(r[t.col.geo_status] || ''),
        is_voided: truthy(r[t.col.is_voided])
      });
    });
  }
  events.sort((a, b) => new Date(a.punched_at) - new Date(b.punched_at));

  return { ok: true, employee_name: emp.name, events: events };
}

/**
 * Edits an existing, not-yet-voided punch: player, Check In/Leave Early,
 * practice location, and/or date+time. Any field left the same as before is
 * simply not logged as a change. Recomputes that day's worked-hours
 * snapshot on the edited row afterward (best-effort only — handleReport()
 * and buildWeeklySummary() never trust this snapshot anyway, they always
 * recompute live from punch_events + the current schedule).
 *
 * One row is appended to the corrections sheet per changed field, so the
 * full before/after history stays auditable there.
 */
function handleEditEvent(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const eventId = String(req.event_id || '').trim();
  const reason = String(req.reason || '').trim();
  const correctedBy = String(req.corrected_by || '').trim();
  if (!eventId) return { ok: false, error: 'BAD_REQUEST', message: 'Missing event.' };
  if (!reason) return { ok: false, error: 'NO_REASON', message: 'Please explain why this is being corrected.' };

  const newCode = String(req.employee_code || '').trim().toUpperCase();
  const newType = String(req.punch_type || '').trim().toUpperCase();
  const newLocId = String(req.practice_loc_id || '').trim();
  const newDate = String(req.date || '').trim();
  const newTime = String(req.time || '').trim();
  if (!newCode) return { ok: false, error: 'BAD_REQUEST', message: 'Please enter a player code.' };
  if (!TYPE_LABEL[newType]) return { ok: false, error: 'BAD_REQUEST', message: 'Please choose Check In or Leave Early.' };
  if (!newDate || !newTime) return { ok: false, error: 'BAD_REQUEST', message: 'Please enter a valid date and time.' };

  const emp = findEmployee(newCode);
  if (!emp) return { ok: false, error: 'NOT_FOUND', message: 'That player code is not registered.' };

  const practiceLoc = readTable(SHEETS.LOCATIONS).rows
    .find(l => truthy(l.is_active) && String(l.loc_id).trim() === newLocId);
  if (!practiceLoc) return { ok: false, error: 'BAD_LOCATION', message: 'Please choose a valid practice location.' };

  const t = readHeader(SHEETS.EVENTS);
  const lastRow = t.sheet.getLastRow();
  if (lastRow < 2) return { ok: false, error: 'NOT_FOUND', message: 'Punch not found.' };
  const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();
  const idx = values.findIndex(r => String(r[t.col.event_id]) === eventId);
  if (idx < 0) return { ok: false, error: 'NOT_FOUND', message: 'Punch not found.' };
  const row = values[idx];
  if (truthy(row[t.col.is_voided])) {
    return { ok: false, error: 'ALREADY_VOIDED', message: 'This punch has already been voided and can’t be edited.' };
  }

  const newPunchedAt = parseDateTime(newDate, newTime);
  const newBusinessDate = businessDate(newPunchedAt);

  const oldCode = String(row[t.col.employee_code]).trim().toUpperCase();
  const oldType = String(row[t.col.punch_type]);
  const oldLocId = String(row[t.col.practice_loc_id] || '').trim();
  const oldPunchedAt = new Date(row[t.col.punched_at]);

  const changes = [];
  if (oldCode !== newCode) changes.push(['employee_code', oldCode, emp.employee_code]);
  if (oldType !== newType) changes.push(['punch_type', oldType, newType]);
  if (oldLocId !== practiceLoc.loc_id) changes.push(['practice_loc_id', oldLocId, practiceLoc.loc_id]);
  if (Math.abs(oldPunchedAt.getTime() - newPunchedAt.getTime()) > 60000) {
    changes.push(['punched_at', oldPunchedAt.toISOString(), newPunchedAt.toISOString()]);
  }
  if (!changes.length) {
    return { ok: false, error: 'NO_CHANGE', message: 'Nothing was changed.' };
  }

  const sheetRow = idx + 2;
  t.sheet.getRange(sheetRow, t.col.employee_code + 1).setValue(emp.employee_code);
  t.sheet.getRange(sheetRow, t.col.employee_name + 1).setValue(emp.name);
  t.sheet.getRange(sheetRow, t.col.loc_id + 1).setValue(String(practiceLoc.type));
  t.sheet.getRange(sheetRow, t.col.loc_name + 1).setValue(MODE_LABEL[String(practiceLoc.type).toUpperCase()] || String(practiceLoc.type));
  t.sheet.getRange(sheetRow, t.col.punch_type + 1).setValue(newType);
  t.sheet.getRange(sheetRow, t.col.practice_loc_id + 1).setValue(practiceLoc.loc_id);
  t.sheet.getRange(sheetRow, t.col.practice_loc_name + 1).setValue(practiceLoc.name);
  t.sheet.getRange(sheetRow, t.col.punched_at + 1).setValue(newPunchedAt);
  t.sheet.getRange(sheetRow, t.col.business_date + 1).setValue(newBusinessDate);

  const dayEvents = getDayEvents(emp.employee_code, newBusinessDate);
  const worked = recomputeDayWorked(emp.employee_code, newBusinessDate, dayEvents);
  t.sheet.getRange(sheetRow, t.col.worked_hours + 1).setValue(worked.hours);
  t.sheet.getRange(sheetRow, t.col.worked_minutes + 1).setValue(worked.minutes);

  changes.forEach(([field, oldVal, newVal]) => {
    appendRowByHeader(SHEETS.CORRECTIONS, {
      correction_id: Utilities.getUuid(),
      original_event_id: eventId,
      employee_code: emp.employee_code,
      field: field,
      old_value: oldVal,
      new_value: newVal,
      reason: reason,
      requested_by: correctedBy,
      approved_by: '',
      corrected_at: new Date()
    });
  });

  return { ok: true, changed: changes.length };
}

/**
 * Voids a punch (never physically deleted, same as the old manual
 * voidEvent() editor function) and logs the reason to the corrections
 * sheet. A already-voided punch can't be voided again.
 */
function handleVoidEvent(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const eventId = String(req.event_id || '').trim();
  const reason = String(req.reason || '').trim();
  const correctedBy = String(req.corrected_by || '').trim();
  if (!eventId) return { ok: false, error: 'BAD_REQUEST', message: 'Missing event.' };
  if (!reason) return { ok: false, error: 'NO_REASON', message: 'Please explain why this punch is being voided.' };

  const t = readHeader(SHEETS.EVENTS);
  const lastRow = t.sheet.getLastRow();
  if (lastRow < 2) return { ok: false, error: 'NOT_FOUND', message: 'Punch not found.' };
  const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();
  const idx = values.findIndex(r => String(r[t.col.event_id]) === eventId);
  if (idx < 0) return { ok: false, error: 'NOT_FOUND', message: 'Punch not found.' };
  const row = values[idx];
  if (truthy(row[t.col.is_voided])) {
    return { ok: false, error: 'ALREADY_VOIDED', message: 'This punch has already been voided.' };
  }

  const sheetRow = idx + 2;
  t.sheet.getRange(sheetRow, t.col.is_voided + 1).setValue(true);

  appendRowByHeader(SHEETS.CORRECTIONS, {
    correction_id: Utilities.getUuid(),
    original_event_id: eventId,
    employee_code: String(row[t.col.employee_code]),
    field: 'is_voided',
    old_value: 'FALSE',
    new_value: 'TRUE',
    reason: reason,
    requested_by: correctedBy,
    approved_by: '',
    corrected_at: new Date()
  });

  return { ok: true };
}

/**
 * Creates one manual (non-live) punch_events row and recomputes that day's
 * worked-hours snapshot on it. Shared by handleAddEvent() (admin-entered,
 * via correction.html) and handleApproveRequest() (an approved player
 * self-service request, via request.html/requests.html) so both paths
 * write the row identically. geo_status is always 'MANUAL' so it's clearly
 * distinguishable from a real GPS-backed punch when the raw sheet is
 * inspected directly; sourceLabel goes into user_agent to say which of the
 * two tools created it.
 */
function createManualPunchEvent(emp, practiceLoc, type, punchedAt, sourceLabel) {
  const bDate = businessDate(punchedAt);
  const eventId = Utilities.getUuid();

  appendRowByHeader(SHEETS.EVENTS, {
    event_id: eventId,
    employee_code: emp.employee_code,
    employee_name: emp.name,
    loc_id: String(practiceLoc.type),
    loc_name: MODE_LABEL[String(practiceLoc.type).toUpperCase()] || String(practiceLoc.type),
    punched_at: punchedAt,
    punch_type: type,
    practice_loc_id: practiceLoc.loc_id,
    practice_loc_name: practiceLoc.name,
    business_date: bDate,
    lat: '', lng: '', accuracy_m: '', distance_m: '',
    geo_status: 'MANUAL',
    address: '', client_uuid: '', client_time: '',
    user_agent: sourceLabel,
    is_voided: false,
    worked_hours: '', worked_minutes: ''
  });

  const dayEvents = getDayEvents(emp.employee_code, bDate);
  const worked = recomputeDayWorked(emp.employee_code, bDate, dayEvents);
  const t = readHeader(SHEETS.EVENTS);
  const newRow = t.sheet.getLastRow();
  t.sheet.getRange(newRow, t.col.worked_hours + 1).setValue(worked.hours);
  t.sheet.getRange(newRow, t.col.worked_minutes + 1).setValue(worked.minutes);

  return { eventId: eventId, businessDate: bDate };
}

/**
 * Manually creates a punch that was never recorded live (e.g. the player
 * genuinely forgot to check in, or was offline and it never queued).
 */
function handleAddEvent(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const code = String(req.employee_code || '').trim().toUpperCase();
  const type = String(req.punch_type || '').trim().toUpperCase();
  const locId = String(req.practice_loc_id || '').trim();
  const date = String(req.date || '').trim();
  const time = String(req.time || '').trim();
  const reason = String(req.reason || '').trim();
  const correctedBy = String(req.corrected_by || '').trim();

  if (!code) return { ok: false, error: 'BAD_REQUEST', message: 'Please enter a player code.' };
  if (!TYPE_LABEL[type]) return { ok: false, error: 'BAD_REQUEST', message: 'Please choose Check In or Leave Early.' };
  if (!date || !time) return { ok: false, error: 'BAD_REQUEST', message: 'Please enter a valid date and time.' };
  if (!reason) return { ok: false, error: 'NO_REASON', message: 'Please explain why this punch is being added.' };

  const emp = findEmployee(code);
  if (!emp) return { ok: false, error: 'NOT_FOUND', message: 'That player code is not registered.' };

  const practiceLoc = readTable(SHEETS.LOCATIONS).rows
    .find(l => truthy(l.is_active) && String(l.loc_id).trim() === locId);
  if (!practiceLoc) return { ok: false, error: 'BAD_LOCATION', message: 'Please choose a valid practice location.' };

  const punchedAt = parseDateTime(date, time);
  const created = createManualPunchEvent(emp, practiceLoc, type, punchedAt, 'admin-correction-tool');

  appendRowByHeader(SHEETS.CORRECTIONS, {
    correction_id: Utilities.getUuid(),
    original_event_id: created.eventId,
    employee_code: emp.employee_code,
    field: '(new punch)',
    old_value: '',
    new_value: TYPE_LABEL[type] + ' @ ' + practiceLoc.name + ' ' +
               Utilities.formatDate(punchedAt, CONFIG.TZ, 'yyyy-MM-dd HH:mm'),
    reason: reason,
    requested_by: correctedBy,
    approved_by: '',
    corrected_at: new Date()
  });

  return { ok: true, event_id: created.eventId };
}


/* ════════════════════════════════════════════
   12. Missed-punch requests (player self-service, admin-approved)
   ════════════════════════════════════════════ */

/**
 * Returns what request.html needs to show the form: the player's own name
 * (from their device token, same as index.html) and every active practice
 * location. Unlike the admin tools, this is gated by the player's device
 * token, not the admin password — a player can only ever submit a request
 * for themselves.
 */
function handleRequestMeta(req) {
  const emp = authenticate(req.token);
  if (!emp) return { ok: false, error: 'AUTH' };

  const locations = readTable(SHEETS.LOCATIONS).rows
    .filter(r => truthy(r.is_active))
    .map(r => ({ id: String(r.loc_id), label: String(r.name) + ' (' + String(r.type) + ')' }));

  return { ok: true, name: emp.name, employee_code: emp.employee_code, locations: locations };
}

/**
 * Records a player's self-reported "I forgot to punch" request as PENDING —
 * it does NOT touch punch_events yet. An admin has to approve it
 * (handleApproveRequest()) before it becomes a real punch. arrival_time is
 * always required (this is fundamentally a "forgot to check in" form);
 * has_early_leave is an optional add-on for when the player also left
 * before the scheduled end without pressing Leave Early, in which case
 * departure_time is required too.
 */
function handleSubmitRequest(req) {
  const emp = authenticate(req.token);
  if (!emp) return { ok: false, error: 'AUTH' };

  const bDate = String(req.business_date || '').trim();
  const locId = String(req.practice_loc_id || '').trim();
  const arrivalTime = String(req.arrival_time || '').trim();
  const hasEarlyLeave = truthy(req.has_early_leave);
  const departureTime = String(req.departure_time || '').trim();
  const reason = String(req.reason || '').trim();

  if (!bDate) return { ok: false, error: 'BAD_REQUEST', message: 'Please choose the practice date.' };
  if (!arrivalTime) return { ok: false, error: 'BAD_REQUEST', message: 'Please enter your arrival time.' };
  if (hasEarlyLeave && !departureTime) {
    return { ok: false, error: 'BAD_REQUEST', message: 'Please enter the time you left early.' };
  }
  if (!reason) return { ok: false, error: 'NO_REASON', message: 'Please explain what happened.' };

  const practiceLoc = readTable(SHEETS.LOCATIONS).rows
    .find(l => truthy(l.is_active) && String(l.loc_id).trim() === locId);
  if (!practiceLoc) return { ok: false, error: 'BAD_LOCATION', message: 'Please choose a valid practice location.' };

  const requestId = Utilities.getUuid();
  appendRowByHeader(SHEETS.REQUESTS, {
    request_id: requestId,
    employee_code: emp.employee_code,
    employee_name: emp.name,
    business_date: bDate,
    practice_loc_id: practiceLoc.loc_id,
    practice_loc_name: practiceLoc.name,
    arrival_time: arrivalTime,
    has_early_leave: hasEarlyLeave,
    departure_time: hasEarlyLeave ? departureTime : '',
    reason: reason,
    status: 'PENDING',
    submitted_at: new Date(),
    reviewed_at: '',
    reviewed_by: '',
    review_note: '',
    arrival_event_id: '',
    departure_event_id: ''
  });

  return { ok: true, request_id: requestId };
}

/**
 * Lists missed-punch requests for requests.html. status defaults to
 * 'PENDING' (the review queue); pass 'ALL' to also see already-approved/
 * rejected ones for context. Requires the shared admin password.
 */
function handleListRequests(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const statusFilter = String(req.status || 'PENDING').trim().toUpperCase();

  const requests = readTable(SHEETS.REQUESTS).rows
    .filter(r => statusFilter === 'ALL' || String(r.status).trim().toUpperCase() === statusFilter)
    .map(r => ({
      request_id: String(r.request_id),
      employee_code: String(r.employee_code),
      employee_name: String(r.employee_name),
      business_date: normalizeDateStr(r.business_date),
      practice_loc_id: String(r.practice_loc_id || ''),
      practice_loc_name: String(r.practice_loc_name || ''),
      arrival_time: padTimeStr(r.arrival_time),
      has_early_leave: truthy(r.has_early_leave),
      departure_time: r.departure_time ? padTimeStr(r.departure_time) : '',
      reason: String(r.reason || ''),
      status: String(r.status || ''),
      submitted_at: r.submitted_at ? new Date(r.submitted_at).toISOString() : '',
      reviewed_at: r.reviewed_at ? new Date(r.reviewed_at).toISOString() : '',
      reviewed_by: String(r.reviewed_by || ''),
      review_note: String(r.review_note || '')
    }));

  requests.sort((a, b) => new Date(a.submitted_at) - new Date(b.submitted_at));

  return { ok: true, requests: requests };
}

/**
 * Approves a pending request: creates the arrival Check In (and, if
 * has_early_leave was set, the departure Leave Early too) via
 * createManualPunchEvent(), then marks the request APPROVED. Only a
 * currently-PENDING request can be approved — already-reviewed ones are
 * left alone to avoid creating duplicate punches from a double-click.
 */
function handleApproveRequest(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const requestId = String(req.request_id || '').trim();
  const reviewedBy = String(req.reviewed_by || '').trim();
  const note = String(req.review_note || '').trim();
  if (!requestId) return { ok: false, error: 'BAD_REQUEST', message: 'Missing request.' };

  const t = readHeader(SHEETS.REQUESTS);
  const lastRow = t.sheet.getLastRow();
  if (lastRow < 2) return { ok: false, error: 'NOT_FOUND', message: 'Request not found.' };
  const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();
  const idx = values.findIndex(r => String(r[t.col.request_id]) === requestId);
  if (idx < 0) return { ok: false, error: 'NOT_FOUND', message: 'Request not found.' };
  const row = values[idx];
  if (String(row[t.col.status]).trim().toUpperCase() !== 'PENDING') {
    return { ok: false, error: 'ALREADY_REVIEWED', message: 'This request has already been reviewed.' };
  }

  return approveRequestRow(t, row, idx + 2, reviewedBy, note);
}

/**
 * Creates the punch(es) for one PENDING request row and marks it APPROVED.
 * Shared by handleApproveRequest() (one) and handleApproveAllRequests()
 * (bulk). `row` is that sheet row's values, `sheetRow` its 1-based row number.
 * The caller has already checked the status is PENDING.
 */
function approveRequestRow(t, row, sheetRow, reviewedBy, note) {
  const code = String(row[t.col.employee_code]).trim().toUpperCase();
  const emp = findEmployee(code);
  if (!emp) return { ok: false, error: 'NOT_FOUND', message: 'That player is no longer registered.' };

  const locId = String(row[t.col.practice_loc_id] || '').trim();
  const practiceLoc = readTable(SHEETS.LOCATIONS).rows.find(l => String(l.loc_id).trim() === locId);
  if (!practiceLoc) {
    return { ok: false, error: 'BAD_LOCATION', message: 'That practice location no longer exists — please reject and ask the player to resubmit.' };
  }

  const bDate = normalizeDateStr(row[t.col.business_date]);
  const arrivalTime = padTimeStr(row[t.col.arrival_time]);
  const hasEarlyLeave = truthy(row[t.col.has_early_leave]);
  const departureTime = row[t.col.departure_time] ? padTimeStr(row[t.col.departure_time]) : '';

  const arrivalAt = parseDateTime(bDate, arrivalTime);
  const arrivalCreated = createManualPunchEvent(emp, practiceLoc, 'IN', arrivalAt, 'player-request-approved');

  let departureEventId = '';
  if (hasEarlyLeave && departureTime) {
    const departureAt = parseDateTime(bDate, departureTime);
    const departureCreated = createManualPunchEvent(emp, practiceLoc, 'OUT', departureAt, 'player-request-approved');
    departureEventId = departureCreated.eventId;
  }

  t.sheet.getRange(sheetRow, t.col.status + 1).setValue('APPROVED');
  t.sheet.getRange(sheetRow, t.col.reviewed_at + 1).setValue(new Date());
  t.sheet.getRange(sheetRow, t.col.reviewed_by + 1).setValue(reviewedBy);
  t.sheet.getRange(sheetRow, t.col.review_note + 1).setValue(note);
  t.sheet.getRange(sheetRow, t.col.arrival_event_id + 1).setValue(arrivalCreated.eventId);
  t.sheet.getRange(sheetRow, t.col.departure_event_id + 1).setValue(departureEventId);

  return { ok: true };
}


/**
 * Approves every PENDING request in one go (or only those listed in
 * req.request_ids, which is what requests.html sends so that only the
 * requests the admin was looking at are approved). A request that can't be
 * approved (player removed, location deleted…) is skipped and reported in
 * `failed` instead of aborting the rest. Holds the script lock so two bulk
 * clicks can't approve the same request twice.
 */
function handleApproveAllRequests(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const reviewedBy = String(req.reviewed_by || '').trim();
  const note = String(req.review_note || '').trim();
  const onlyIds = Array.isArray(req.request_ids)
    ? req.request_ids.map(id => String(id).trim()) : null;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { ok: false, error: 'BUSY', message: 'Another approval is in progress — please try again in a moment.' };
  }
  try {
    const t = readHeader(SHEETS.REQUESTS);
    const lastRow = t.sheet.getLastRow();
    if (lastRow < 2) return { ok: true, approved: 0, failed: [] };
    const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();

    let approved = 0;
    const failed = [];
    values.forEach((row, i) => {
      if (String(row[t.col.status]).trim().toUpperCase() !== 'PENDING') return;
      const id = String(row[t.col.request_id]);
      if (onlyIds && onlyIds.indexOf(id) === -1) return;

      let r;
      try {
        r = approveRequestRow(t, row, i + 2, reviewedBy, note);
      } catch (err) {
        logError(err);
        r = { ok: false, message: 'Server error.' };
      }
      if (r.ok) approved++;
      else failed.push({
        request_id: id,
        employee_name: String(row[t.col.employee_name]),
        business_date: normalizeDateStr(row[t.col.business_date]),
        message: r.message || r.error || 'Failed.'
      });
    });

    return { ok: true, approved: approved, failed: failed };
  } finally {
    lock.releaseLock();
  }
}

/** Rejects a pending request — no punch_events row is created. Requires a reason, shown back to the player if they ever check their request's status. */
function handleRejectRequest(req) {
  if (!checkReportPassword(req.password)) {
    return { ok: false, error: 'BAD_PASSWORD', message: 'Incorrect password.' };
  }

  const requestId = String(req.request_id || '').trim();
  const reviewedBy = String(req.reviewed_by || '').trim();
  const note = String(req.review_note || '').trim();
  if (!requestId) return { ok: false, error: 'BAD_REQUEST', message: 'Missing request.' };
  if (!note) return { ok: false, error: 'NO_REASON', message: 'Please explain why this request is being rejected.' };

  const t = readHeader(SHEETS.REQUESTS);
  const lastRow = t.sheet.getLastRow();
  if (lastRow < 2) return { ok: false, error: 'NOT_FOUND', message: 'Request not found.' };
  const values = t.sheet.getRange(2, 1, lastRow - 1, t.headers.length).getValues();
  const idx = values.findIndex(r => String(r[t.col.request_id]) === requestId);
  if (idx < 0) return { ok: false, error: 'NOT_FOUND', message: 'Request not found.' };
  if (String(values[idx][t.col.status]).trim().toUpperCase() !== 'PENDING') {
    return { ok: false, error: 'ALREADY_REVIEWED', message: 'This request has already been reviewed.' };
  }

  const sheetRow = idx + 2;
  t.sheet.getRange(sheetRow, t.col.status + 1).setValue('REJECTED');
  t.sheet.getRange(sheetRow, t.col.reviewed_at + 1).setValue(new Date());
  t.sheet.getRange(sheetRow, t.col.reviewed_by + 1).setValue(reviewedBy);
  t.sheet.getRange(sheetRow, t.col.review_note + 1).setValue(note);

  return { ok: true };
}
