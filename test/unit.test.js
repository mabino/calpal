import test from 'node:test';
import assert from 'node:assert/strict';

import {
  addMinutes,
  buildGoogleUrl,
  buildIcs,
  buildOutlookUrl,
  buildYahooUrl,
  detectSource,
  extractInput,
  formatBasic,
  formatIso,
  parseBasicDate,
  parseGoogleUrl,
  parseIcs,
  parseIsoDate,
  parseOutlookUrl,
  parseYahooUrl,
} from '../src/calpal.js';

// ---------------------------------------------------------------------------
// Date parsing / formatting
// ---------------------------------------------------------------------------

test('parseBasicDate handles UTC, floating, short, and date-only tokens', () => {
  assert.deepEqual(parseBasicDate('20260829T140000Z'), { raw: '20260829T140000', utc: true, dateOnly: false });
  assert.deepEqual(parseBasicDate('20260829T140000'), { raw: '20260829T140000', utc: false, dateOnly: false });
  assert.deepEqual(parseBasicDate('20260829T1400'), { raw: '20260829T140000', utc: false, dateOnly: false });
  assert.deepEqual(parseBasicDate('20260829'), { raw: '20260829', utc: false, dateOnly: true });
  assert.equal(parseBasicDate('not-a-date'), null);
});

test('parseIsoDate handles Z, offsets, floating, and date-only values', () => {
  assert.deepEqual(parseIsoDate('2026-08-29T14:00:00Z'), { raw: '20260829T140000', utc: true, dateOnly: false });
  assert.deepEqual(parseIsoDate('2026-08-29T14:00'), { raw: '20260829T140000', utc: false, dateOnly: false });
  assert.deepEqual(parseIsoDate('2026-08-29'), { raw: '20260829', utc: false, dateOnly: true });
  // +02:00 offset converts to UTC
  assert.deepEqual(parseIsoDate('2026-08-29T16:00:00+02:00'), { raw: '20260829T140000', utc: true, dateOnly: false });
  assert.equal(parseIsoDate('29/08/2026'), null);
});

test('formatters round-trip between basic and ISO forms', () => {
  const t = parseBasicDate('20260829T140000Z');
  assert.equal(formatBasic(t), '20260829T140000Z');
  assert.equal(formatIso(t), '2026-08-29T14:00:00Z');
  const d = parseBasicDate('20260829');
  assert.equal(formatBasic(d), '20260829');
  assert.equal(formatIso(d), '2026-08-29');
});

test('addMinutes crosses day boundaries correctly', () => {
  const t = parseBasicDate('20261231T233000Z');
  assert.equal(addMinutes(t, 45).raw, '20270101T001500');
});

// ---------------------------------------------------------------------------
// Input extraction
// ---------------------------------------------------------------------------

test('extractInput pulls the URL out of .webloc XML and decodes entities', () => {
  const webloc = `<?xml version="1.0" encoding="UTF-8"?>
<plist version="1.0"><dict><key>URL</key>
<string>https://example.com/x?a=1&amp;b=2</string></dict></plist>`;
  assert.deepEqual(extractInput(webloc), { kind: 'url', value: 'https://example.com/x?a=1&b=2' });
});

test('extractInput accepts bare URLs, .url files, ICS text, and URLs inside prose', () => {
  assert.equal(extractInput('  https://example.com/a  ').value, 'https://example.com/a');
  assert.equal(extractInput('[InternetShortcut]\nURL=https://example.com/b\n').value, 'https://example.com/b');
  assert.equal(extractInput('BEGIN:VCALENDAR\nEND:VCALENDAR').kind, 'ics');
  assert.equal(extractInput('click here: https://example.com/c to add').value, 'https://example.com/c');
  assert.throws(() => extractInput('no links here'), /Could not find/);
  assert.throws(() => extractInput('   '), /Nothing to translate/);
});

// ---------------------------------------------------------------------------
// Source detection
// ---------------------------------------------------------------------------

test('detectSource recognizes each provider', () => {
  assert.equal(detectSource('https://www.google.com/calendar/render?action=TEMPLATE'), 'google');
  assert.equal(detectSource('https://calendar.google.com/calendar/render?action=TEMPLATE'), 'google');
  assert.equal(detectSource('https://outlook.live.com/calendar/0/action/compose?rru=addevent'), 'outlook');
  assert.equal(detectSource('https://outlook.office.com/calendar/action/compose'), 'office365');
  assert.equal(detectSource('https://calendar.yahoo.com/?v=60'), 'yahoo');
  assert.equal(detectSource('webcal://example.com/feed.ics'), 'ics-url');
  assert.equal(detectSource('https://example.com/event.ics'), 'ics-url');
  assert.throws(() => detectSource('https://example.com/nothing'), /Unrecognized/);
});

// ---------------------------------------------------------------------------
// Provider parsers
// ---------------------------------------------------------------------------

test('parseGoogleUrl extracts title, dates, and location', () => {
  const event = parseGoogleUrl(
    'https://www.google.com/calendar/render?text=Express+Haircut&action=TEMPLATE&dates=20260829T140000Z/20260829T143000Z&location=4+Gordon+Avenue,+Lawrenceville,+NJ+08648,+USA',
  );
  assert.equal(event.title, 'Express Haircut');
  assert.equal(event.location, '4 Gordon Avenue, Lawrenceville, NJ 08648, USA');
  assert.equal(formatBasic(event.start), '20260829T140000Z');
  assert.equal(formatBasic(event.end), '20260829T143000Z');
  assert.equal(event.allDay, false);
});

test('parseGoogleUrl flags all-day events', () => {
  const event = parseGoogleUrl('https://calendar.google.com/calendar/render?action=TEMPLATE&text=Trip&dates=20260901/20260903');
  assert.equal(event.allDay, true);
  assert.equal(event.start.raw, '20260901');
  assert.equal(event.end.raw, '20260903');
});

test('parseOutlookUrl extracts subject, ISO dates, body, and all-day flag', () => {
  const event = parseOutlookUrl(
    'https://outlook.live.com/calendar/0/action/compose?rru=addevent&subject=Standup&startdt=2026-08-29T14:00:00Z&enddt=2026-08-29T14:30:00Z&location=Zoom&body=Daily+sync',
  );
  assert.equal(event.title, 'Standup');
  assert.equal(event.location, 'Zoom');
  assert.equal(event.description, 'Daily sync');
  assert.equal(formatIso(event.start), '2026-08-29T14:00:00Z');
  assert.equal(event.allDay, false);

  const allDay = parseOutlookUrl(
    'https://outlook.live.com/calendar/0/action/compose?subject=Holiday&startdt=2026-09-01&enddt=2026-09-02&allday=true',
  );
  assert.equal(allDay.allDay, true);
  assert.equal(allDay.start.dateOnly, true);
});

test('parseYahooUrl extracts fields and computes end from dur', () => {
  const event = parseYahooUrl(
    'https://calendar.yahoo.com/?v=60&title=Lunch&st=20260829T120000Z&dur=0130&in_loc=Cafe&desc=Team+lunch',
  );
  assert.equal(event.title, 'Lunch');
  assert.equal(event.location, 'Cafe');
  assert.equal(formatBasic(event.end), '20260829T133000Z');
});

test('parseIcs reads a VEVENT with folding, escaping, and all-day dates', () => {
  const ics = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'BEGIN:VEVENT',
    'UID:abc@example.com',
    'DTSTAMP:20260801T000000Z',
    'DTSTART:20260829T140000Z',
    'DTEND:20260829T143000Z',
    'SUMMARY:Express',
    '  Haircut',
    'LOCATION:4 Gordon Avenue\\, Lawrenceville\\, NJ',
    'DESCRIPTION:Line one\\nLine two',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');
  const event = parseIcs(ics);
  assert.equal(event.title, 'Express Haircut');
  assert.equal(event.location, '4 Gordon Avenue, Lawrenceville, NJ');
  assert.equal(event.description, 'Line one\nLine two');
  assert.equal(formatBasic(event.start), '20260829T140000Z');

  const allDayIcs = 'BEGIN:VEVENT\nDTSTART;VALUE=DATE:20260901\nDTEND;VALUE=DATE:20260902\nSUMMARY:Holiday\nEND:VEVENT';
  assert.equal(parseIcs(allDayIcs).allDay, true);
  assert.throws(() => parseIcs('BEGIN:VEVENT\nSUMMARY:No date\nEND:VEVENT'), /DTSTART/);
});

// ---------------------------------------------------------------------------
// Generators
// ---------------------------------------------------------------------------

const EVENT = {
  title: 'Express Haircut',
  location: '4 Gordon Avenue, Lawrenceville, NJ 08648, USA',
  description: '',
  start: { raw: '20260829T140000', utc: true, dateOnly: false },
  end: { raw: '20260829T143000', utc: true, dateOnly: false },
  allDay: false,
};

test('buildGoogleUrl produces a valid render link', () => {
  const url = new URL(buildGoogleUrl(EVENT));
  assert.equal(url.hostname, 'calendar.google.com');
  assert.equal(url.searchParams.get('action'), 'TEMPLATE');
  assert.equal(url.searchParams.get('text'), 'Express Haircut');
  assert.equal(url.searchParams.get('dates'), '20260829T140000Z/20260829T143000Z');
});

test('buildOutlookUrl produces live and office compose links', () => {
  const live = new URL(buildOutlookUrl(EVENT, 'outlook.live.com'));
  assert.equal(live.hostname, 'outlook.live.com');
  assert.equal(live.pathname, '/calendar/0/action/compose');
  assert.equal(live.searchParams.get('rru'), 'addevent');
  assert.equal(live.searchParams.get('subject'), 'Express Haircut');
  assert.equal(live.searchParams.get('startdt'), '2026-08-29T14:00:00Z');
  assert.equal(live.searchParams.get('enddt'), '2026-08-29T14:30:00Z');

  const office = new URL(buildOutlookUrl(EVENT, 'outlook.office.com'));
  assert.equal(office.pathname, '/calendar/action/compose');
});

test('buildYahooUrl produces a v=60 link', () => {
  const url = new URL(buildYahooUrl(EVENT));
  assert.equal(url.hostname, 'calendar.yahoo.com');
  assert.equal(url.searchParams.get('title'), 'Express Haircut');
  assert.equal(url.searchParams.get('st'), '20260829T140000Z');
  assert.equal(url.searchParams.get('et'), '20260829T143000Z');
});

test('buildIcs is deterministic with injected uid/now and escapes text', () => {
  const ics = buildIcs(
    { ...EVENT, description: 'Cut, wash; done' },
    { uid: 'fixed@calpal', now: new Date(Date.UTC(2026, 7, 24, 12, 0, 0)) },
  );
  assert.match(ics, /UID:fixed@calpal\r\n/);
  assert.match(ics, /DTSTAMP:20260824T120000Z\r\n/);
  assert.match(ics, /DTSTART:20260829T140000Z\r\n/);
  assert.match(ics, /DTEND:20260829T143000Z\r\n/);
  assert.match(ics, /SUMMARY:Express Haircut\r\n/);
  assert.match(ics, /DESCRIPTION:Cut\\, wash\\; done\r\n/);
  // Round-trips through our own parser
  const parsed = parseIcs(ics);
  assert.equal(parsed.title, 'Express Haircut');
  assert.equal(parsed.description, 'Cut, wash; done');
});

test('generators default a missing end time', () => {
  const noEnd = { ...EVENT, end: null };
  assert.equal(new URL(buildGoogleUrl(noEnd)).searchParams.get('dates'), '20260829T140000Z/20260829T150000Z');
  const allDay = { ...EVENT, end: null, allDay: true, start: { raw: '20260901', utc: false, dateOnly: true } };
  assert.equal(new URL(buildGoogleUrl(allDay)).searchParams.get('dates'), '20260901/20260902');
});
