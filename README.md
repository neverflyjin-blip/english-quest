# English Quest

Interactive English homework missions for young learners, with progress saved to the teacher's Google Sheet.

- `index.html` – student missions page. Each student opens it with their own link: `?s=<student key>`.
- `teacher.html` – teacher view (needs the teacher PIN from the records sheet).
- `missions-meta.json` – mission titles and step names for the teacher view.
- `audio/` – word and listening audio.
- `apps-script/` – the Google Apps Script backend (records service). It holds no secrets; student keys and the teacher PIN live in the private Google Sheet.
- `config.js` – the records service address.
