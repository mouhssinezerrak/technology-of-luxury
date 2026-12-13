# The Technology of Luxury

The registration site for *The Technology of Luxury: Innovation and the Future of Beauty, Fashion, Fragrance, Jewelry, and Sportswear*, a live Zoom panel presented by Saint Mary's College, Notre Dame, Indiana, and hosted by Dr. James Gillespie.

Thursday, April 15, 2027, 2:00–2:50 PM ET.

Live at https://mouhssinezerrak.github.io/technology-of-luxury/

## What's here

| Path | What it is |
|---|---|
| `index.html` | The whole site in one self-contained file. It is built from the design canvas, so don't edit it by hand. |
| `LaCandelaria.otf` | The site font, used for all text. |
| `Janelotus.ttf` | The script font for James's signature. |
| `images/` | Committee photos, favicon, Apple touch icon and `share-v10.png`, the link-preview image. |
| `email/attendee-confirmation.html` | The confirmation email template, with `{{FIRST_NAME}}` and `{{ZOOM_LINK}}` placeholders. |
| `email/header-blue.png`, `email/signature.png` | Images used in the email. |
| `email/event.ics` | The calendar invitation (18:00–18:50 UTC, with a 1-hour alert). |
| `apps-script/Code.gs` | A copy of the Apps Script attached to the registrations sheet. |

## How registration works

1. The site's form sends name, email, role and organization to the Apps Script web app.
2. The script adds a row to the REGISTRATIONS tab of the Google Sheet and checks for duplicate emails.
3. It sends the confirmation email, built from `email/attendee-confirmation.html`, with the Zoom link from SETTINGS!B5.

## Updating the site

1. Edit `Main.dc.html` in the design canvas.
2. Build `index.html` from it with `build.py`, replacing the canvas upload paths with the repo paths (`images/…`, `LaCandelaria.otf`, `Janelotus.ttf`).
3. Commit and push to `main`. GitHub Pages updates in about a minute.
