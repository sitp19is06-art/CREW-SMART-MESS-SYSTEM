# Digital Meal Registration System — Google Apps Script Pilot

## What this pilot includes
- Two-step employee experience: applicant Employee ID verification, then dynamic meal eligibility for each beneficiary.
- One applicant can register one or many beneficiaries.
- Each beneficiary's Breakfast / Lunch / Dinner entitlement is checked against `EMPLOYEE_MASTER`.
- Only today and tomorrow are selectable.
- Registration cut-offs: Breakfast previous day 23:00; Lunch service day 09:30; Dinner service day 14:30 (Asia/Kolkata). The cut-off is exclusive: registration at or after the deadline is rejected.
- Duplicate active registrations are blocked by service date + beneficiary ID + session.
- On-screen receipt; no email field or email notification.
- PIN-protected mess dashboard with live registered / pending / served counts and serving confirmation.
- Activity log for registration and food-serving actions.

## Important deployment boundary
This package is a ready-to-install Apps Script project, not a deployment into your Google account. A spreadsheet owner must install and authorize it in the organization's Google Workspace. Do not deploy the employee application as publicly accessible. Recommended: deploy for users in your organization only. Employees do not enter an email in the form; Google Workspace access may still require them to sign in to the organization's account.

## Installation
1. Create a new Google Spreadsheet in the organization's controlled Google Workspace account.
2. Open **Extensions → Apps Script**.
3. Replace the default `Code.gs` with the supplied `Code.gs`.
4. Add HTML files named exactly: `Index`, `Dashboard`, and `Styles`; paste the matching supplied files.
5. In Apps Script **Project Settings**, set the time zone to `Asia/Kolkata`.
6. Save. Run `setupMealSystem()` from the editor and approve the requested permissions.
7. Return to the spreadsheet and refresh. The `Meal Registration` menu should appear.
8. Populate `EMPLOYEE_MASTER` from HR-approved master data. Required columns:
   - Employee ID (unique; case-insensitive)
   - Employee Name
   - Breakfast: YES / NO
   - Lunch: YES / NO
   - Dinner: YES / NO
   - Status: ACTIVE / INACTIVE
9. From the spreadsheet menu, choose **Meal Registration → Set / Change Mess PIN** and set a strong PIN of at least 8 characters.
10. Deploy: **Deploy → New deployment → Web app**.
    - Execute as: **Me**
    - Who has access: **Anyone within [your organization]**
    - Do not choose public / anyone access.
11. Copy the Web App URL. Employee form: the URL itself. Mess dashboard: append `?page=dashboard`.
12. Share the employee URL or create a QR code for it. Share the dashboard URL and PIN only with authorized mess staff.

## Sheet structure
- `EMPLOYEE_MASTER`: HR-maintained entitlement master.
- `MEAL_REGISTRATION`: one row per beneficiary per session.
- `MESS_DASHBOARD`: reserved dashboard sheet / note.
- `SETTINGS`: cut-off times (editable as HH:mm).
- `ACTIVITY_LOG`: registration and serving events.

## Operational rules
- A beneficiary's eligibility is validated server-side again at submission; browser-side controls are not trusted.
- If any row in a multi-person submission fails validation, the entire submission is rejected. This avoids partial or misleading receipts.
- To allow a new application after a prior record is cancelled, a cancellation workflow must first be added. This pilot intentionally does not expose cancellation to employees.
- `MESS_PIN` is a shared operational control. Rotate it periodically and restrict access to the spreadsheet and Apps Script project.
- Protect `EMPLOYEE_MASTER`, `SETTINGS`, and the raw registration sheet from ordinary employee edits. Mess staff should use the dashboard rather than edit the raw database.
- Use a separate test spreadsheet and test IDs before production.

## Test checklist
1. Active employee eligible for all three sessions.
2. Employee eligible for only one or two sessions.
3. Inactive and unknown IDs.
4. Applicant registering for multiple beneficiaries.
5. Ineligible session tampering (must be rejected server-side).
6. Same employee/date/session duplicate (must be rejected).
7. Breakfast cutoff before and after 23:00 the previous day.
8. Lunch cutoff before and after 09:30 on service date.
9. Dinner cutoff before and after 14:30 on service date.
10. Mess PIN sign-in, search, mark served, and duplicate serving prevention.
11. Two simultaneous submissions for the same employee/session.
12. Confirm that the script and spreadsheet time zones are Asia/Kolkata.

## Notes / limitations
- This uses Apps Script HTML Service as a dynamic form because native Google Forms cannot dynamically query a spreadsheet and generate beneficiary-specific session choices in the same live form.
- Google Apps Script quotas, Workspace administrator policies, and concurrent access limits apply. For 250 employees, this is a reasonable low-cost pilot, but monitor execution logs and quota usage during the trial.
- The initial build assumes one selected service date applies to all beneficiaries in one submission. Separate dates require separate submissions.
- The mess PIN is a practical pilot gate, not enterprise-grade identity management. For production, consider restricting the dashboard to a dedicated mess Google Group or named staff accounts.
