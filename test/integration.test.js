import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';

import { translate, parseIcs, parseOutlookUrl, parseYahooUrl } from '../src/calpal.js';

const FIXTURE = fileURLToPath(new URL('./fixtures/add-to-google-calendar.webloc', import.meta.url));

// The primary acceptance case: the real "Add to My Google Calendar.webloc"
// file, pasted verbatim, translates into every other format.
test('translates the Add to Google Calendar webloc into all other formats', async () => {
  const webloc = await readFile(FIXTURE, 'utf8');
  const result = translate(webloc, { uid: 'fixed@calpal', now: new Date(Date.UTC(2026, 7, 24)) });

  assert.equal(result.source, 'google');
  assert.equal(result.event.title, 'Express Haircut');
  assert.equal(result.event.location, '4 Gordon Avenue, Lawrenceville, NJ 08648, USA');
  assert.equal(result.event.allDay, false);

  // Outlook.com
  const outlook = new URL(result.outputs.outlook);
  assert.equal(outlook.hostname, 'outlook.live.com');
  assert.equal(outlook.searchParams.get('subject'), 'Express Haircut');
  assert.equal(outlook.searchParams.get('startdt'), '2026-08-29T14:00:00Z');
  assert.equal(outlook.searchParams.get('enddt'), '2026-08-29T14:30:00Z');
  assert.equal(outlook.searchParams.get('location'), '4 Gordon Avenue, Lawrenceville, NJ 08648, USA');

  // Office 365
  assert.equal(new URL(result.outputs.office365).hostname, 'outlook.office.com');

  // Yahoo
  const yahoo = new URL(result.outputs.yahoo);
  assert.equal(yahoo.searchParams.get('title'), 'Express Haircut');
  assert.equal(yahoo.searchParams.get('st'), '20260829T140000Z');
  assert.equal(yahoo.searchParams.get('et'), '20260829T143000Z');

  // ICS (Apple Calendar)
  assert.match(result.outputs.ics, /BEGIN:VCALENDAR/);
  assert.match(result.outputs.ics, /DTSTART:20260829T140000Z/);
  assert.match(result.outputs.ics, /DTEND:20260829T143000Z/);
  assert.match(result.outputs.ics, /SUMMARY:Express Haircut/);
  assert.match(result.outputs.ics, /LOCATION:4 Gordon Avenue\\, Lawrenceville\\, NJ 08648\\, USA/);
});

// Round-trip: every generated output, parsed back, yields the same event.
test('outputs round-trip losslessly through their own parsers', async () => {
  const webloc = await readFile(FIXTURE, 'utf8');
  const original = translate(webloc).event;

  const viaGoogle = translate(translate(webloc).outputs.google).event;
  const viaOutlook = parseOutlookUrl(translate(webloc).outputs.outlook);
  const viaYahoo = parseYahooUrl(translate(webloc).outputs.yahoo);
  const viaIcs = parseIcs(translate(webloc).outputs.ics);

  for (const [name, event] of [
    ['google', viaGoogle],
    ['outlook', viaOutlook],
    ['yahoo', viaYahoo],
    ['ics', viaIcs],
  ]) {
    assert.equal(event.title, original.title, `${name}: title`);
    assert.equal(event.location, original.location, `${name}: location`);
    assert.equal(event.start.raw, original.start.raw, `${name}: start`);
    assert.equal(event.end.raw, original.end.raw, `${name}: end`);
    assert.equal(event.allDay, original.allDay, `${name}: allDay`);
  }
});

test('translates an Outlook link to Google and ICS', () => {
  const result = translate(
    'https://outlook.live.com/calendar/0/action/compose?rru=addevent&subject=Standup&startdt=2026-08-29T14:00:00Z&enddt=2026-08-29T14:30:00Z&location=Zoom',
  );
  assert.equal(result.source, 'outlook');
  const google = new URL(result.outputs.google);
  assert.equal(google.searchParams.get('text'), 'Standup');
  assert.equal(google.searchParams.get('dates'), '20260829T140000Z/20260829T143000Z');
});

test('translates pasted ICS text to provider links', () => {
  const ics = [
    'BEGIN:VCALENDAR',
    'BEGIN:VEVENT',
    'DTSTART:20260829T140000Z',
    'DTEND:20260829T143000Z',
    'SUMMARY:Express Haircut',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\n');
  const result = translate(ics);
  assert.equal(result.source, 'ics');
  assert.match(result.outputs.google, /calendar\.google\.com/);
  assert.match(result.outputs.yahoo, /calendar\.yahoo\.com/);
});

test('rejects unusable input with helpful errors', () => {
  assert.throws(() => translate('https://example.com/nothing'), /Unrecognized/);
  assert.throws(() => translate('https://example.com/feed.ics'), /paste its contents/);
  assert.throws(
    () => translate('https://calendar.google.com/calendar/render?action=TEMPLATE&text=NoDates'),
    /start date/,
  );
});

// The index.html page must reference the same module the tests exercise.
test('index.html imports the tested module', async () => {
  const html = await readFile(fileURLToPath(new URL('../index.html', import.meta.url)), 'utf8');
  assert.match(html, /from '\.\/src\/calpal\.js(\?v=[0-9a-f]+)?'/);
});
