# HLG AI CV Screening
Google Apps Script tool: Form → Sheet → AI score → HR approval → email.

## Setup
1. Link the Google Form to a Sheet with tabs "Applications" and "Job Descriptions".
2. Paste these files into Extensions → Apps Script.
3. Add the Drive API (v3) under Services.
4. Add GEMINI_API_KEY in Project Settings → Script Properties.
5. Run verifySetup, installTriggers and installHrDecisionTrigger.

## AI models
- Main: gemini-3.8-flash
- Backup: gemini-3.5-flash-lite (used if the main model is busy or rate-limited)
