/**
 * calpal — translate "Add to calendar" links between providers.
 *
 * Canonical event shape:
 *   { title, location, description, start, end, allDay }
 * where start/end are { raw: 'YYYYMMDDTHHMMSS' | 'YYYYMMDD', utc: boolean, dateOnly: boolean }.
 * All-day ranges use an exclusive end date (the iCalendar/Google convention).
 */

// ---------------------------------------------------------------------------
// Date helpers
// ---------------------------------------------------------------------------

function pad(n) {
  return String(n).padStart(2, '0');
}

export function toBasicUtc(date) {
  return (
    `${date.getUTCFullYear()}${pad(date.getUTCMonth() + 1)}${pad(date.getUTCDate())}` +
    `T${pad(date.getUTCHours())}${pad(date.getUTCMinutes())}${pad(date.getUTCSeconds())}`
  );
}

/** Parse iCalendar "basic" format: 20260829T140000Z, 20260829T1400, 20260829 */
export function parseBasicDate(token) {
  const trimmed = token.trim();
  const utc = /z$/i.test(trimmed);
  const t = trimmed.replace(/z$/i, '');
  if (/^\d{8}$/.test(t)) return { raw: t, utc: false, dateOnly: true };
  if (/^\d{8}T\d{6}$/.test(t)) return { raw: t, utc, dateOnly: false };
  if (/^\d{8}T\d{4}$/.test(t)) return { raw: `${t}00`, utc, dateOnly: false };
  return null;
}

/** Parse ISO 8601 (Outlook style): 2026-08-29T14:00:00Z, 2026-08-29T14:00+02:00, 2026-08-29 */
export function parseIsoDate(value) {
  const s = value.trim();
  let m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (m) return { raw: `${m[1]}${m[2]}${m[3]}`, utc: false, dateOnly: true };
  m = /^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?(Z|[+-]\d{2}:?\d{2})?$/i.exec(s);
  if (!m) return null;
  const sec = m[6] || '00';
  const offset = m[7];
  if (!offset || offset.toUpperCase() === 'Z') {
    return {
      raw: `${m[1]}${m[2]}${m[3]}T${m[4]}${m[5]}${sec}`,
      utc: Boolean(offset),
      dateOnly: false,
    };
  }
  const normalizedOffset = offset.includes(':')
    ? offset
    : `${offset.slice(0, 3)}:${offset.slice(3)}`;
  const date = new Date(`${m[1]}-${m[2]}-${m[3]}T${m[4]}:${m[5]}:${sec}${normalizedOffset}`);
  return { raw: toBasicUtc(date), utc: true, dateOnly: false };
}

function basicToDate(t) {
  return new Date(Date.UTC(
    Number(t.raw.slice(0, 4)),
    Number(t.raw.slice(4, 6)) - 1,
    Number(t.raw.slice(6, 8)),
    t.dateOnly ? 0 : Number(t.raw.slice(9, 11)),
    t.dateOnly ? 0 : Number(t.raw.slice(11, 13)),
    t.dateOnly ? 0 : Number(t.raw.slice(13, 15)),
  ));
}

export function addMinutes(t, minutes) {
  const d = basicToDate(t);
  d.setUTCMinutes(d.getUTCMinutes() + minutes);
  return { raw: toBasicUtc(d), utc: t.utc, dateOnly: false };
}

export function addDays(t, days) {
  const d = basicToDate(t);
  d.setUTCDate(d.getUTCDate() + days);
  return { raw: toBasicUtc(d).slice(0, 8), utc: false, dateOnly: true };
}

/** Format for Google/Yahoo links: basic format, trailing Z when UTC. */
export function formatBasic(t) {
  if (t.dateOnly) return t.raw;
  return t.raw + (t.utc ? 'Z' : '');
}

/** Format for Outlook links: extended ISO 8601. */
export function formatIso(t) {
  const r = t.raw;
  const date = `${r.slice(0, 4)}-${r.slice(4, 6)}-${r.slice(6, 8)}`;
  if (t.dateOnly) return date;
  return `${date}T${r.slice(9, 11)}:${r.slice(11, 13)}:${r.slice(13, 15)}${t.utc ? 'Z' : ''}`;
}

// ---------------------------------------------------------------------------
// Input extraction (raw URL, .webloc plist, ICS text)
// ---------------------------------------------------------------------------

function decodeXmlEntities(s) {
  return s
    .replace(/&#x([0-9a-f]+);/gi, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(Number(dec)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

/**
 * Pull a usable payload out of whatever was pasted: a bare URL, the XML of a
 * .webloc/.url file, ICS text, or prose containing a link.
 * Returns { kind: 'url' | 'ics', value }.
 */
export function extractInput(input) {
  const text = input.trim();
  if (!text) throw new Error('Nothing to translate — paste a link or ICS text.');

  if (/BEGIN:(VCALENDAR|VEVENT)/i.test(text)) {
    return { kind: 'ics', value: text };
  }

  // .webloc plist (XML flavor)
  const weblocMatch = /<key>\s*URL\s*<\/key>\s*<string>([\s\S]*?)<\/string>/i.exec(text);
  if (weblocMatch) {
    return { kind: 'url', value: decodeXmlEntities(weblocMatch[1].trim()) };
  }

  // Windows .url / .desktop files
  const iniMatch = /^URL\s*=\s*(\S+)/im.exec(text);
  if (iniMatch) {
    return { kind: 'url', value: iniMatch[1] };
  }

  if (/^(https?|webcal):\/\//i.test(text) && !/\s/.test(text)) {
    return { kind: 'url', value: text };
  }

  // Last resort: first URL-looking thing anywhere in the text
  // (also covers binary-plist .webloc files read as text).
  const urlMatch = /(https?|webcal):\/\/[^\s"'<>\\]+/i.exec(text);
  if (urlMatch) {
    return { kind: 'url', value: urlMatch[0] };
  }

  throw new Error('Could not find a calendar link or ICS data in the pasted text.');
}

// ---------------------------------------------------------------------------
// Provider detection + parsers
// ---------------------------------------------------------------------------

export function detectSource(url) {
  let parsed;
  try {
    parsed = new URL(url.replace(/^webcal:/i, 'https:'));
  } catch {
    throw new Error(`Not a valid URL: ${url}`);
  }
  const host = parsed.hostname.toLowerCase();
  const path = parsed.pathname.toLowerCase();

  if ((host.endsWith('google.com') && path.includes('/calendar')) || host === 'calendar.google.com') {
    return 'google';
  }
  if (host === 'outlook.live.com' || host === 'outlook.office.com' || host === 'outlook.office365.com') {
    return host === 'outlook.live.com' ? 'outlook' : 'office365';
  }
  if (host === 'calendar.yahoo.com' || (host.endsWith('yahoo.com') && path.startsWith('/calendar'))) {
    return 'yahoo';
  }
  if (/^webcal:/i.test(url) || /\.ics(\?|$)/i.test(url)) {
    return 'ics-url';
  }
  throw new Error(`Unrecognized calendar link host: ${parsed.hostname}`);
}

function emptyEvent() {
  return { title: '', location: '', description: '', start: null, end: null, allDay: false };
}

export function parseGoogleUrl(url) {
  const params = new URL(url).searchParams;
  const event = emptyEvent();
  event.title = params.get('text') || '';
  event.location = params.get('location') || '';
  event.description = params.get('details') || '';
  const dates = params.get('dates');
  if (dates) {
    const [startTok, endTok] = dates.split('/');
    event.start = startTok ? parseBasicDate(startTok) : null;
    event.end = endTok ? parseBasicDate(endTok) : null;
  }
  if (event.start?.dateOnly) event.allDay = true;
  return event;
}

export function parseOutlookUrl(url) {
  const params = new URL(url).searchParams;
  const event = emptyEvent();
  event.title = params.get('subject') || '';
  event.location = params.get('location') || '';
  event.description = params.get('body') || '';
  const start = params.get('startdt');
  const end = params.get('enddt');
  if (start) event.start = parseIsoDate(start) || parseBasicDate(start);
  if (end) event.end = parseIsoDate(end) || parseBasicDate(end);
  event.allDay = (params.get('allday') || '').toLowerCase() === 'true' || Boolean(event.start?.dateOnly);
  if (event.allDay) {
    if (event.start && !event.start.dateOnly) {
      event.start = { raw: event.start.raw.slice(0, 8), utc: false, dateOnly: true };
    }
    if (event.end && !event.end.dateOnly) {
      event.end = { raw: event.end.raw.slice(0, 8), utc: false, dateOnly: true };
    }
  }
  return event;
}

export function parseYahooUrl(url) {
  const params = new URL(url).searchParams;
  const event = emptyEvent();
  event.title = params.get('title') || '';
  event.location = params.get('in_loc') || '';
  event.description = params.get('desc') || '';
  const st = params.get('st');
  const et = params.get('et');
  const dur = params.get('dur');
  if (st) event.start = parseBasicDate(st) || parseIsoDate(st);
  if (et) event.end = parseBasicDate(et) || parseIsoDate(et);
  if (dur && dur.toLowerCase() === 'allday') {
    event.allDay = true;
  } else if (dur && !event.end && event.start && /^\d{3,4}$/.test(dur)) {
    const minutes = Number(dur.slice(0, -2)) * 60 + Number(dur.slice(-2));
    event.end = addMinutes(event.start, minutes);
  }
  if (event.start?.dateOnly) event.allDay = true;
  return event;
}

function unescapeIcsText(s) {
  return s
    .replace(/\\n/gi, '\n')
    .replace(/\\,/g, ',')
    .replace(/\\;/g, ';')
    .replace(/\\\\/g, '\\');
}

export function parseIcs(text) {
  // Unfold continuation lines (RFC 5545 §3.1)
  const unfolded = text.replace(/\r\n/g, '\n').replace(/\n[ \t]/g, '');
  const lines = unfolded.split('\n');
  const event = emptyEvent();
  let inEvent = false;
  for (const line of lines) {
    if (/^BEGIN:VEVENT/i.test(line)) { inEvent = true; continue; }
    if (/^END:VEVENT/i.test(line)) break;
    if (!inEvent) continue;
    const m = /^([^:;]+)((?:;[^:]*)?):(.*)$/.exec(line);
    if (!m) continue;
    const prop = m[1].toUpperCase();
    const paramsPart = m[2].toUpperCase();
    const value = m[3].trim();
    switch (prop) {
      case 'SUMMARY': event.title = unescapeIcsText(value); break;
      case 'LOCATION': event.location = unescapeIcsText(value); break;
      case 'DESCRIPTION': event.description = unescapeIcsText(value); break;
      case 'DTSTART':
        event.start = parseBasicDate(value);
        if (paramsPart.includes('VALUE=DATE') || event.start?.dateOnly) event.allDay = true;
        break;
      case 'DTEND':
        event.end = parseBasicDate(value);
        break;
      default: break;
    }
  }
  if (!event.start) throw new Error('ICS data has no DTSTART — cannot determine when the event is.');
  return event;
}

// ---------------------------------------------------------------------------
// Generators
// ---------------------------------------------------------------------------

function ensureEnd(event) {
  if (event.end) return event.end;
  if (!event.start) return null;
  return event.allDay || event.start.dateOnly
    ? addDays(event.start, 1)
    : addMinutes(event.start, 60);
}

export function buildGoogleUrl(event) {
  const params = new URLSearchParams();
  params.set('action', 'TEMPLATE');
  if (event.title) params.set('text', event.title);
  if (event.start) {
    const end = ensureEnd(event);
    params.set('dates', `${formatBasic(event.start)}/${formatBasic(end)}`);
  }
  if (event.location) params.set('location', event.location);
  if (event.description) params.set('details', event.description);
  return `https://calendar.google.com/calendar/render?${params.toString()}`;
}

export function buildOutlookUrl(event, host = 'outlook.live.com') {
  const params = new URLSearchParams();
  params.set('path', '/calendar/action/compose');
  params.set('rru', 'addevent');
  if (event.title) params.set('subject', event.title);
  if (event.start) {
    params.set('startdt', formatIso(event.start));
    const end = ensureEnd(event);
    if (end) params.set('enddt', formatIso(end));
  }
  if (event.allDay) params.set('allday', 'true');
  if (event.location) params.set('location', event.location);
  if (event.description) params.set('body', event.description);
  const basePath = host === 'outlook.live.com' ? '/calendar/0/action/compose' : '/calendar/action/compose';
  return `https://${host}${basePath}?${params.toString()}`;
}

export function buildYahooUrl(event) {
  const params = new URLSearchParams();
  params.set('v', '60');
  if (event.title) params.set('title', event.title);
  if (event.start) {
    params.set('st', formatBasic(event.start));
    if (event.allDay) {
      params.set('dur', 'allday');
    } else {
      const end = ensureEnd(event);
      if (end) params.set('et', formatBasic(end));
    }
  }
  if (event.location) params.set('in_loc', event.location);
  if (event.description) params.set('desc', event.description);
  return `https://calendar.yahoo.com/?${params.toString()}`;
}

function escapeIcsText(s) {
  return s
    .replace(/\\/g, '\\\\')
    .replace(/;/g, '\\;')
    .replace(/,/g, '\\,')
    .replace(/\r?\n/g, '\\n');
}

function icsDate(t) {
  if (t.dateOnly) return t.raw;
  return t.raw + (t.utc ? 'Z' : '');
}

/**
 * Build ICS text (Apple Calendar, Outlook desktop, etc.).
 * Pass { uid, now } for deterministic output in tests.
 */
export function buildIcs(event, { uid, now } = {}) {
  const stamp = toBasicUtc(now || new Date()) + 'Z';
  const end = ensureEnd(event);
  const lines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//calpal//calendar link translator//EN',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    'BEGIN:VEVENT',
    `UID:${uid || `${stamp}-${Math.abs(hashCode(JSON.stringify(event)))}@calpal`}`,
    `DTSTAMP:${stamp}`,
  ];
  if (event.start) {
    lines.push(event.start.dateOnly
      ? `DTSTART;VALUE=DATE:${icsDate(event.start)}`
      : `DTSTART:${icsDate(event.start)}`);
  }
  if (end) {
    lines.push(end.dateOnly
      ? `DTEND;VALUE=DATE:${icsDate(end)}`
      : `DTEND:${icsDate(end)}`);
  }
  if (event.title) lines.push(`SUMMARY:${escapeIcsText(event.title)}`);
  if (event.location) lines.push(`LOCATION:${escapeIcsText(event.location)}`);
  if (event.description) lines.push(`DESCRIPTION:${escapeIcsText(event.description)}`);
  lines.push('END:VEVENT', 'END:VCALENDAR');
  return lines.join('\r\n') + '\r\n';
}

function hashCode(s) {
  let h = 0;
  for (let i = 0; i < s.length; i += 1) {
    h = ((h << 5) - h + s.charCodeAt(i)) | 0;
  }
  return h;
}

// ---------------------------------------------------------------------------
// Top-level translate
// ---------------------------------------------------------------------------

const PARSERS = {
  google: parseGoogleUrl,
  outlook: parseOutlookUrl,
  office365: parseOutlookUrl,
  yahoo: parseYahooUrl,
};

/**
 * Translate any supported input into every output format.
 * Returns { source, event, outputs: { google, outlook, office365, yahoo, ics } }.
 */
export function translate(input, options = {}) {
  const extracted = extractInput(input);
  let source;
  let event;
  if (extracted.kind === 'ics') {
    source = 'ics';
    event = parseIcs(extracted.value);
  } else {
    source = detectSource(extracted.value);
    if (source === 'ics-url') {
      throw new Error(
        'That link points to an .ics file. Download it, open it in a text editor, and paste its contents here instead.',
      );
    }
    event = PARSERS[source](extracted.value);
  }
  if (!event.start) {
    throw new Error('The link did not include a start date/time, so there is nothing to translate.');
  }
  return {
    source,
    event,
    outputs: {
      google: buildGoogleUrl(event),
      outlook: buildOutlookUrl(event, 'outlook.live.com'),
      office365: buildOutlookUrl(event, 'outlook.office.com'),
      yahoo: buildYahooUrl(event),
      ics: buildIcs(event, options),
    },
  };
}
