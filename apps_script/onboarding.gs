/**
 * Client Onboarding Pipeline — Google Apps Script
 * 
 * Replaces: Sales call → WhatsApp KYC docs → manual folder creation →
 *           3 separate emails → notepad tracking. (2–3 days per client)
 * 
 * After: Form submit → Drive folder created → Welcome email sent →
 *        CRM sheet updated → Compliance checklist generated. (< 5 minutes)
 * 
 * Trigger: Google Form onSubmit
 * Sheets: CLIENT_TRACKER_SHEET_ID
 * Drive: ONBOARDING_FOLDER_ID (parent folder for all client folders)
 */

// ── Config ────────────────────────────────────────────────────────────────────

const CONFIG = {
  ONBOARDING_FOLDER_ID: PropertiesService.getScriptProperties().getProperty("ONBOARDING_FOLDER_ID"),
  TRACKER_SHEET_ID: PropertiesService.getScriptProperties().getProperty("TRACKER_SHEET_ID"),
  COMPLIANCE_TEMPLATE_ID: PropertiesService.getScriptProperties().getProperty("COMPLIANCE_TEMPLATE_ID"),
  WELCOME_EMAIL_TEMPLATE: PropertiesService.getScriptProperties().getProperty("WELCOME_EMAIL_TEMPLATE"),
  ANALYST_EMAIL: PropertiesService.getScriptProperties().getProperty("ANALYST_EMAIL"),
  FIRM_NAME: "Sampadha Research Financial Limited",
  SEBI_REG: "INH000XXXXX",
};

// ── Main Trigger ──────────────────────────────────────────────────────────────

/**
 * Called on every Google Form submission.
 * e.response = FormResponse object
 */
function onFormSubmit(e) {
  const response = e.response;
  const client = parseFormResponse(response);

  Logger.log(`[onboarding] New client: ${client.name} (${client.pan})`);

  try {
    // 1. Create Drive folder structure
    const folders = createClientFolders(client);
    client.folderId = folders.root.getId();
    client.folderUrl = folders.root.getUrl();

    // 2. Generate compliance checklist doc
    const checklistUrl = generateComplianceChecklist(client, folders.compliance);

    // 3. Send welcome email to client
    sendWelcomeEmail(client, checklistUrl);

    // 4. Send internal alert to analyst
    sendInternalAlert(client, folders);

    // 5. Log to CRM tracker sheet
    logToTracker(client, folders, checklistUrl);

    Logger.log(`[onboarding] Complete for ${client.name} in ${Date.now() - response.getTimestamp().getTime()}ms`);

  } catch (err) {
    Logger.log(`[onboarding] ERROR for ${client.name}: ${err}`);
    // Alert analyst on failure — don't silently fail
    GmailApp.sendEmail(
      CONFIG.ANALYST_EMAIL,
      `[ALERT] Onboarding failed: ${client.name}`,
      `Client onboarding automation failed.\n\nClient: ${client.name}\nPAN: ${client.pan}\nError: ${err}\n\nPlease complete onboarding manually.`
    );
  }
}

// ── Form Parser ───────────────────────────────────────────────────────────────

function parseFormResponse(response) {
  const answers = {};
  response.getItemResponses().forEach(itemResponse => {
    const title = itemResponse.getItem().getTitle();
    answers[title] = itemResponse.getResponse();
  });

  return {
    name: answers["Full Name"] || "",
    email: answers["Email Address"] || "",
    phone: answers["Mobile Number"] || "",
    pan: (answers["PAN Number"] || "").toUpperCase(),
    aadhaar: answers["Aadhaar Number"] || "",
    address: answers["Residential Address"] || "",
    occupation: answers["Occupation"] || "",
    income_range: answers["Annual Income Range"] || "",
    investment_experience: answers["Investment Experience"] || "",
    risk_profile: answers["Risk Profile"] || "",
    plan: answers["Subscription Plan"] || "Basic",
    referral: answers["Referred By"] || "",
    submitted_at: response.getTimestamp(),
    client_id: generateClientId(answers["PAN Number"]),
  };
}

function generateClientId(pan) {
  const date = new Date();
  const yyMM = `${String(date.getFullYear()).slice(2)}${String(date.getMonth() + 1).padStart(2, "0")}`;
  const panSuffix = (pan || "XXXXX").slice(-4);
  return `SAMP${yyMM}${panSuffix}`;
}

// ── Drive Folder Structure ────────────────────────────────────────────────────

function createClientFolders(client) {
  const parent = DriveApp.getFolderById(CONFIG.ONBOARDING_FOLDER_ID);

  // Root: "SAMP2405ABCD — Rajesh Kumar"
  const rootName = `${client.client_id} — ${client.name}`;
  const root = parent.createFolder(rootName);

  // Sub-folders
  const kyc = root.createFolder("01_KYC_Documents");
  const compliance = root.createFolder("02_Compliance");
  const reports = root.createFolder("03_Research_Reports");
  const correspondence = root.createFolder("04_Correspondence");

  // Set sharing — view only for client
  root.addViewer(client.email);

  Logger.log(`[folders] Created: ${rootName}`);
  return { root, kyc, compliance, reports, correspondence };
}

// ── Compliance Checklist ──────────────────────────────────────────────────────

function generateComplianceChecklist(client, complianceFolder) {
  // Copy template
  const template = DriveApp.getFileById(CONFIG.COMPLIANCE_TEMPLATE_ID);
  const copy = template.makeCopy(
    `Compliance_Checklist_${client.client_id}.docx`,
    complianceFolder
  );

  // Replace placeholders in the copy
  const doc = DocumentApp.openById(copy.getId());
  const body = doc.getBody();

  const replacements = {
    "{{CLIENT_NAME}}": client.name,
    "{{CLIENT_ID}}": client.client_id,
    "{{PAN}}": client.pan,
    "{{PLAN}}": client.plan,
    "{{DATE}}": Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy"),
    "{{SEBI_REG}}": CONFIG.SEBI_REG,
    "{{FIRM_NAME}}": CONFIG.FIRM_NAME,
  };

  Object.entries(replacements).forEach(([placeholder, value]) => {
    body.replaceText(placeholder, value);
  });

  doc.saveAndClose();
  return copy.getUrl();
}

// ── Email Senders ─────────────────────────────────────────────────────────────

function sendWelcomeEmail(client, checklistUrl) {
  const subject = `Welcome to ${CONFIG.FIRM_NAME} — Account Activated`;
  const body = `
Dear ${client.name},

Welcome to ${CONFIG.FIRM_NAME} (SEBI Registration: ${CONFIG.SEBI_REG}).

Your account has been successfully created:
• Client ID: ${client.client_id}
• Subscription: ${client.plan}
• Activation Date: ${Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy")}

Your research reports will be shared in your dedicated Drive folder:
${client.folderUrl}

Please complete your KYC verification within 7 days by uploading documents to:
${client.folderUrl}

SEBI Compliance Checklist (please review):
${checklistUrl}

For any queries:
📞 WhatsApp: +91-XXXXXXXXXX
📧 Email: research@sampadha.com

Regards,
Research Team
${CONFIG.FIRM_NAME}

---
This is an automated message. SEBI Reg: ${CONFIG.SEBI_REG}
  `.trim();

  GmailApp.sendEmail(client.email, subject, body, {
    name: CONFIG.FIRM_NAME,
    replyTo: "research@sampadha.com",
  });

  Logger.log(`[email] Welcome sent to ${client.email}`);
}

function sendInternalAlert(client, folders) {
  const subject = `[NEW CLIENT] ${client.name} — ${client.plan} plan`;
  const body = `
New client onboarded automatically.

Client ID: ${client.client_id}
Name: ${client.name}
PAN: ${client.pan}
Phone: ${client.phone}
Plan: ${client.plan}
Risk Profile: ${client.risk_profile}
Referral: ${client.referral || "Direct"}

Drive Folder: ${folders.root.getUrl()}

Next steps:
□ Verify PAN (NSDL portal)
□ Collect KYC docs (WhatsApp follow-up if not uploaded in 48h)
□ Add to research report distribution list
□ Schedule onboarding call if premium plan
  `.trim();

  GmailApp.sendEmail(CONFIG.ANALYST_EMAIL, subject, body);
}

// ── CRM Tracker ───────────────────────────────────────────────────────────────

function logToTracker(client, folders, checklistUrl) {
  const sheet = SpreadsheetApp.openById(CONFIG.TRACKER_SHEET_ID)
    .getSheetByName("Clients");

  if (!sheet) throw new Error("Clients sheet not found in tracker spreadsheet");

  // Add header row if sheet is empty
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "Client ID", "Name", "Email", "Phone", "PAN",
      "Plan", "Risk Profile", "Status", "Folder URL",
      "Checklist URL", "Onboarded At", "KYC Complete", "Notes"
    ]);
    sheet.getRange(1, 1, 1, 13).setFontWeight("bold").setBackground("#1a73e8").setFontColor("white");
  }

  sheet.appendRow([
    client.client_id,
    client.name,
    client.email,
    client.phone,
    client.pan,
    client.plan,
    client.risk_profile,
    "Active",
    folders.root.getUrl(),
    checklistUrl,
    Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy HH:mm"),
    "Pending",
    "",
  ]);

  Logger.log(`[tracker] Logged ${client.client_id} to CRM`);
}

// ── Utilities ─────────────────────────────────────────────────────────────────

/**
 * Manual trigger for testing — run this from Apps Script editor.
 * Simulates a form submission with dummy data.
 */
function testOnboarding() {
  const mockClient = {
    name: "Test Client",
    email: Session.getActiveUser().getEmail(),
    phone: "9999999999",
    pan: "ABCDE1234F",
    aadhaar: "XXXX-XXXX-XXXX",
    address: "Hyderabad, Telangana",
    occupation: "Business",
    income_range: "10L-25L",
    investment_experience: "3-5 years",
    risk_profile: "Moderate",
    plan: "Premium",
    referral: "Test Run",
    submitted_at: new Date(),
    client_id: "SAMP_TEST_001",
  };

  const folders = createClientFolders(mockClient);
  mockClient.folderId = folders.root.getId();
  mockClient.folderUrl = folders.root.getUrl();

  Logger.log(`Test run complete. Folder: ${mockClient.folderUrl}`);
}
