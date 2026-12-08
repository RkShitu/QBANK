# Question Bank Pro v5 — Studio update
1. Back up your existing Google Sheet and repository.
2. Replace Apps Script with Code.gs, run setupDatabase from the editor, deploy a new version as a web app (execute as owner). Default admin123 is seeded only if absent; change immediately. Public bootstrap intentionally exposes question data and answers.
3. Set DEFAULT_API_URL in app.js to the deployed /exec URL. Upload index.html, app.js, style.css together. Do not publish Code.gs or the spreadsheet itself if unnecessary.
4. Hard refresh. Test login, question filtering, chapter allocation, manual selection, sets and print on a test sheet first.
5. Chapter rows accept exact MCQ/CQ counts or relative percentage weights for unassigned counts. Shortages are reported. Cognitive ratios are editable presets, not verified board rules.
6. PDF uses browser print / Save as PDF. Word is HTML-based .doc, not native DOCX; layout can differ. Custom fonts require local availability in Word. Set preview is generated from the editable base questions; independent per-set editing is not implemented.
7. Syntax checked only; live Apps Script and browser acceptance tests remain necessary. Existing upload, model test and admin features retained from v4.4. Duplicate destructive cleaner disabled to preserve provenance.
