# NISHLAB workshop page (workshop.nishlabcreations.online)

Static page for GitHub Pages. Files: index.html, thanks/index.html, failed/index.html, logo.jpg, CNAME, backend/workshop-backend.gs (not served; paste into Apps Script).

Turn-on order
1. Publish the Firestore rules in nishlab-crm/FIRESTORE-RULES-WORKSHOP.md (registrations are saved without this).
2. Add the DNS record at BigRock: CNAME  workshop -> nishad011.github.io ; enable Pages + HTTPS on this repo.
3. Payments: in a new Apps Script project paste backend/workshop-backend.gs, add Script properties PAYU_KEY and PAYU_SALT, run setupWorkshop(), deploy as web app (execute as you, access Anyone), then put the web app URL into CFG.PAY_URL in index.html.
4. Set CFG.TIMINGS in index.html once the session timings are final.
