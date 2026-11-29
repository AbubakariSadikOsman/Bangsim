# Baŋsim – Lessons

A computer-lab learning site for Basic 7–9 learners (word processing, typing, quizzes, a community flyer project), with a teacher dashboard.

- `index.html` – the whole app (one file). Hosted on Netlify.
- `db.gs` – the Google Apps Script back end. It records every learner in a Google Sheet and keeps each learner's full work in Google Drive.

## How tracking works

Each time a learner signs in or finishes something, the app saves their record to the Apps Script web app. The script keeps one row per learner in the **Learners** sheet. If the same learner uses two computers, the two copies are merged into one row. When the internet drops, the app keeps the work in the browser and sends it again later.

## Set-up

1. **Database:** follow the steps at the top of `db.gs`: paste it into a new Apps Script project, run `setup`, then deploy it as a web app (Execute as: Me, Who has access: Anyone).
2. **Connect the app:** in `index.html`, find `const DB_DEFAULT=` and fill in the `/exec` URL and the **school key**:
   ```js
   const DB_DEFAULT={url:'https://script.google.com/macros/s/…/exec',key:'ABC123'};
   ```
3. **Deploy:** push to GitHub. Netlify publishes every push to `main` (see `netlify.toml`; there is no build step).
4. **Teacher:** open the site, go to Teacher, change the PIN from the default 1234, and enter the **teacher key** to see the whole class.

The school key is visible in the page source; it only lets someone save learner records. The teacher key is never stored in this repo. It is typed only on the teacher's computer, and only it can see the class or change marks.
