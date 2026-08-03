# HKUST Enrollment Workshop

## Phase 1 — Survey

The workbook `HKUST_Enrollment_Workshop_Survey_Design.xlsx` contains:

- Microsoft Forms settings for responses from HKUST organization accounts.
- A question-by-question Form Blueprint.
- A Responses schema aligned with the survey fields.
- Data validation and organizer-only tracking fields.
- A formula-driven Dashboard for demand analysis.

## Recommended workflow

1. Build the survey in Microsoft Forms using the `Form Blueprint` sheet.
2. Restrict access to the HKUST organization and record respondent identity.
3. Export or link responses to Excel.
4. Paste aligned response columns into the `Responses` sheet.
5. Review the `Dashboard`, urgent needs, open questions, and consent fields.
6. Use approved aggregate findings to plan the Workshop website.

## Privacy rule

Do not publish HKUST email addresses, names, or identifiable free-text responses. Only use aggregate results and questions with explicit anonymous-quote consent.

## Next code phase

Place website source files in this project directory. A later phase can add:

- `index.html`
- `styles.css`
- `app.js`
- `data/workshop-content.json`
- an optional conversion script from reviewed Excel/CSV data to anonymous website content
