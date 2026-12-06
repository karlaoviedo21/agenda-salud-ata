# Health Calendar · ATA Consultores

A calendar of health-sector awareness days (global and Venezuela), built with the ATA Consultores brand identity.

**[View the live site →](https://agenda-de-salud-ata.vercel.app)**

<p align="center">
  <a href="https://agenda-de-salud-ata.vercel.app"><img src="screenshot.png" alt="Health Calendar screenshot" width="100%" /></a>
</p>

## Features

- **Three views:** Month, Week and List, with filters and search.
- **142 awareness dates**, including movable ones (for example "second Thursday of the month").
- **Live data:** the page reads a Google Sheet through an Apps Script JSON API and falls back to bundled data if the API is unavailable.
- **Calendar subscription:** one-click subscribe to a public Google Calendar.
- **Email digests:** weekly and monthly emails sent from Apps Script.
- **Embeddable:** `?embed=1` hides the logo bar and reports the page height to the host site, so it fits inside a WordPress/Elementor page.
- **No build step:** a single static HTML page.

## Files

| File | What it is |
|---|---|
| `index.html` | The full calendar (Month / Week / List views, filters, search, subscription). Static page, no build. |
| `ata-logo.webp` / `ata-logo.png` | ATA logo (webp for the web, png for emails). |
| `vercel.json` | Cache headers and permission to be embedded in an iframe. |
| `embed-wordpress.html` | Snippet to paste into an Elementor HTML widget. |
| `AgendaSaludATA.gs` | Google Sheets script: weekly and monthly emails, subscribable Google Calendar and JSON API for the site. |
| `efemerides.csv` | Master list of awareness dates (142 entries) as imported into the sheet. |

## Configuration

At the top of the `<script>` in `index.html`:

```js
var CONFIG = {
  API_URL: "https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec",
  CALENDARIO_ID: "YOUR_CALENDAR_ID@group.calendar.google.com"
};
```

- `API_URL`: the Apps Script web app that serves the sheet as JSON. The site reads the sheet live; if the API fails, it uses the data bundled in the file.
- `CALENDARIO_ID`: ID of the public Google Calendar. Enables the "Subscribe to calendar" button.

## Movable-date rules ("Regla" column in the sheet)

| Rule | Meaning |
|---|---|
| empty | Fixed date (Month + Day) |
| `JUE#2` | 2nd Thursday of the month |
| `DOM#U` | Last Sunday of the month |
| `VIE#U` + Day 19 | Last Friday on or before the 19th |
| `ULTDIA` | Last day of the month |

## Deployment

Hosted on Vercel. The repository is connected to the project, so every commit to `main` publishes a new version.
