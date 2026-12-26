# Driver shift booking

Replaces one-to-one WhatsApp shift planning with a shared calendar.

**Live demo:** add your GitHub Pages link here. Made-up data, resets on reload.

## Features
- Planner assigns a shift to a driver, who confirms or declines it
- Planner posts open shifts: first come, first served
- Drivers set availability and record finish time and rest
- 12 hours guaranteed pay, extra hours counted separately

## Stack
Google Apps Script, Google Sheets, plain HTML and JavaScript.

## Run your own copy
1. Create an empty Google Sheet, then open Extensions > Apps Script.
2. Paste `app/Code.gs`, add an HTML file named `Index` with `app/Index.html`.
3. Run `setup` once, then deploy as a web app.

## Limitations
No login in this version: use made-up data only.
