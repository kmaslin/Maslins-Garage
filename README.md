# Maslin's Garage

Family fuel log and car maintenance tracker (a Fuelly replacement). Single-file web app hosted on GitHub Pages.

- `index.html` — the app. No personal data lives here.
- `backend/maslin_garage_backend.gs` — Apps Script bound to the "Maslin Garage Backend" Google Sheet (tabs: Cars, Fuel, Service, Schedule). Reads are open; writes need the family password (`FAMILY_PASSWORD` script property).
