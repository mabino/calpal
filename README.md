# calpal

Paste any "Add to calendar" link — get it in every other format.

**Live app:** https://mabino.github.io/calpal/

Sites hand out event links for one calendar and leave everyone else out: an
"Add to Google Calendar" link is useless if you live in Outlook or Apple
Calendar. calpal translates between all of them, entirely in your browser —
nothing is uploaded anywhere.

## What it accepts

- **Google Calendar** links (`google.com/calendar/render?action=TEMPLATE&…`)
- **Outlook.com / Office 365** compose links (`outlook.live.com`, `outlook.office.com`)
- **Yahoo Calendar** links (`calendar.yahoo.com/?v=60&…`)
- **ICS text** — paste the contents of an `.ics` file (the usual "Add to Apple
  Calendar" format)
- **macOS `.webloc` and Windows `.url` files** — paste their contents or drop
  the file straight onto the input box
- A URL buried inside any pasted text

## What it produces

For every input, one click each for:

- Google Calendar
- Outlook.com
- Office 365 / Outlook work accounts
- Yahoo Calendar
- Apple Calendar — a downloadable `.ics` file (also works with desktop Outlook,
  Thunderbird, Fantastical, …), plus the raw ICS text

Each output also has a copy button so you can share the translated link.

## Development

The app is a static page (`index.html`) plus one dependency-free ES module
(`src/calpal.js`) shared by the page and the test suite.

`index.html` imports the module as `./src/calpal.js?v=<content hash>` so a CDN or
browser cache can never pair a new page with an old module. After editing
`src/calpal.js`, run `npm run stamp` (or
`docker run --rm -v "$PWD:/app" -w /app node:20-alpine node scripts/stamp.mjs`);
the test suite fails while the stamp is stale.

Run the tests in Docker (no local Node required):

```sh
docker-compose run --rm test
# or without compose:
docker build -t calpal-test . && docker run --rm calpal-test
```

Or with local Node 18+:

```sh
npm test
```

Serve the app locally:

```sh
docker-compose up serve   # http://localhost:3000
```

## Deployment

Pushes to `main` run the containerized test suite in GitHub Actions and, on
success, deploy the site to GitHub Pages.
