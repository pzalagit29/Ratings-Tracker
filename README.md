# Credit Ratings Tracker Web App

Hosted Streamlit app for reviewing agency email digests and appending approved rating actions to the supplied master workbook. Office users only need a modern browser; Python and packages run on the host.

## Deploy
1. Push this folder to a private GitHub repository.
2. In Streamlit Community Cloud (or your organisation's approved Streamlit host), create an app from the repository and set the main file to `app.py`.
3. The host installs `requirements.txt` automatically.
4. Restrict access to authorised users. Do not deploy confidential issuer data on a public app.

## Daily workflow
1. Upload the current `Ratings Tracker.xlsx`.
2. Upload every agency email for the day (`.msg`, `.eml`, `.pdf`, `.docx`, `.xlsx`, `.txt`, `.html`).
3. Process. The backend parses digest rows and follows agency redirect / PDF links.
4. Inspect Candidate Rows, Email / Entry Audit and Source Files. Approve only checked rows.
5. Download the updated master. The uploaded original is never overwritten.

## Important
- A source link that fails is logged as needing review / could not read; it is not silently treated as a valid rationale.
- Only approved rows are appended. The separate Review Log retains source and decision information.
- The app uses a host-side HTTP client to follow links. Some agency pages may block automated retrieval; these remain manual-review cases.
- This is a decision-support tool, not an autonomous credit analyst. Check the original agency release before approval.
- The image-derived policy notes are represented in the in-app Rules panel. The ambiguous handwriting about India Ratings' annexure/minimum condition is deliberately flagged for human confirmation instead of hard-coding an uncertain interpretation.
