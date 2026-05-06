# client-onboarding-pipeline

Google Apps Script automation that replaces 2–3 days of manual client onboarding at a SEBI-registered research firm with a < 5-minute automated flow.

## Before vs After

| Step | Before | After |
|------|--------|-------|
| KYC collection | WhatsApp → manual save → rename files | Google Form → auto-upload |
| Folder creation | Manual Drive folder + sub-folders | Auto-created on submit |
| Welcome email | Copy-paste template, 3 separate emails | Auto-sent, personalized |
| CRM update | Notepad / Excel, manual entry | Auto-logged to Sheets |
| Compliance checklist | Manual Word doc per client | Auto-generated from template |
| Total time | 2–3 days | < 5 minutes |

## Architecture

```
Client fills Google Form
        │
        ▼ onFormSubmit() trigger
        │
        ├── parseFormResponse()          Extract all fields
        │
        ├── createClientFolders()        Drive: root/KYC/Compliance/Reports/Correspondence
        │       └── addViewer(client)    Client gets view access to their folder
        │
        ├── generateComplianceChecklist()  Copy SEBI template → replace placeholders
        │
        ├── sendWelcomeEmail()           Personalized email with folder + checklist links
        │
        ├── sendInternalAlert()          Analyst notified with next steps checklist
        │
        └── logToTracker()              CRM Sheets updated with full client record
```

## Google Form Fields

```
Full Name *
Email Address *
Mobile Number *
PAN Number *
Aadhaar Number *
Residential Address *
Occupation *
Annual Income Range *
Investment Experience *
Risk Profile * (Conservative / Moderate / Aggressive)
Subscription Plan * (Basic / Standard / Premium)
Referred By (optional)
```

## Setup

### 1. Create the Google Form
Build the form with fields above. Note the form ID from the URL.

### 2. Link to Apps Script
Form → ⋮ → Script editor → paste `onboarding.gs`

### 3. Set Script Properties
Script editor → Project Settings → Script Properties:
```
ONBOARDING_FOLDER_ID  = <Drive folder ID for all client folders>
TRACKER_SHEET_ID      = <Sheets ID for CRM tracker>
COMPLIANCE_TEMPLATE_ID = <Drive ID of SEBI compliance checklist template>
ANALYST_EMAIL         = research@yourfirm.com
```

### 4. Set Trigger
Triggers → Add trigger → `onFormSubmit` → From form → On form submit

### 5. Test
Run `testOnboarding()` from the editor to verify the full flow before going live.

## Drive Folder Structure per Client

```
SAMP2405ABCD — Client Name/
├── 01_KYC_Documents/      ← Client uploads PAN, Aadhaar, photo here
├── 02_Compliance/         ← Auto-generated SEBI checklist
├── 03_Research_Reports/   ← Analyst drops monthly reports here
└── 04_Correspondence/     ← Email trails, call notes
```

## SEBI Compliance Note

Client IDs follow format: `SAMP{YY}{MM}{PAN_LAST_4}` — ensures unique, traceable IDs that can be cross-referenced with SEBI audit logs. All KYC documents stored in firm-controlled Drive, not personal drives.

## Postmortem: The missing PAN validation bug

**Date:** March 2025  
**Impact:** 3 clients onboarded with invalid PAN format (lowercase, spaces)  
**Root cause:** Form had no PAN validation — clients typed "abcde 1234 f" instead of "ABCDE1234F"  
**Fix:** Added `.toUpperCase().replace(/\s/g, "")` in `parseFormResponse()`. Added Google Form regex validation: `[A-Z]{5}[0-9]{4}[A-Z]{1}`  
**Prevention:** All PAN references now go through `sanitizePAN()` helper before storage
