/**
 * ============================================================
 * HOW TO ADD MODULE 1 TO YOUR SCRIPT
 * ============================================================
 *
 * STEP 1: Copy everything between the MODULE 1 START and
 *         MODULE 1 END markers below.
 *
 * STEP 2: In your Apps Script editor (Extensions > Apps Script), 
 *         delete any existing code and paste this in.
 *
 * STEP 3: Save the project (disk icon) and rename it 
 *         to "CRM Training".
 *
 * STEP 4: Reload your Google Sheet. You will see a new menu:
 *         🚀 CRM Training > Module 1 — Raw Gmail Pull.
 * ============================================================
 */

/**
 * ============================================================
 * 📬 GMAIL PRIORITY CRM — Training Module
 * ============================================================
 * A progressive, level-by-level script that teaches how to
 * build a revenue-first inbox triage system.
 *
 * Each module adds one concept. Previous modules always work.
 * Scratchpad sheets let you inspect data at each stage.
 *
 * Current module: 1 — Hello Gmail (Raw Pull)
 * ============================================================
 */


// ============================================================
// MODULE 1: HELLO GMAIL
// Concept:  Connecting Apps Script to Gmail.
//           Understanding the difference between a Thread
//           and a Message — the foundation of everything.
// Output:   Raw_Dump_[timestamp] (a new sheet each run)
// ============================================================

/**
 * KEY CONCEPT: Thread vs Message
 *
 * Gmail organises email into Threads (conversations) and
 * Messages (individual emails within a conversation).
 *
 * GmailApp.search() returns Threads.
 * thread.getMessages() returns the Messages inside.
 *
 * We always look at the LAST message in a thread because it
 * tells us exactly where the ball lies:
 *   - getFrom() → Who dominated the last exchange?
 *   - getDate() → How long has this been silent?
 *   - getPlainBody() → What was the context?
 *
 * This single line is the logic anchor for every advanced module:
 *   const lastMessage = messages[messages.length - 1];
 */

function level1_RawPull() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Human-readable timestamp for the sheet name
  const formattedDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  const sheetName = "Raw_Dump_" + formattedDate;

  // 1.1 TEST: Check if it exists
  const existingSheet = ss.getSheetByName(sheetName);

  // 1.2 IF EXISTS: Delete it
  if (existingSheet) {
    ss.deleteSheet(existingSheet);
  }

  // 1.3 NOW it is safe to create
  const sheet = ss.insertSheet(sheetName);

  const query = "newer_than:7d";
  const threads = GmailApp.search(query, 0, 10);

  // 2. Define headers and append them
  const headers = [
    "Subject",
    "Message Count",
    "Last Message From",
    "Last Message Date",
    "Snippet (Preview)"
  ];
  sheet.appendRow(headers);

  // 3. Format Headers: Bold and Freeze the top row
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#f3f3f3"); // Optional: light grey background
  sheet.setFrozenRows(1);

  threads.forEach(thread => {
    const messages = thread.getMessages();
    const lastMessage = messages[messages.length - 1];

    // Get the first 100 characters of the email body to act as a snippet
    const bodySnippet = lastMessage.getPlainBody().substring(0, 100).replace(/\n/g, " ");

    sheet.appendRow([
      thread.getFirstMessageSubject(),
      thread.getMessageCount(),
      lastMessage.getFrom(),
      lastMessage.getDate(),
      bodySnippet // Use our manually created snippet
    ]);
  });

  // Activate the new sheet so the user sees it immediately
  ss.setActiveSheet(sheet);

  SpreadsheetApp.getUi().alert(
    "✅ Module 1 complete: " + threads.length + " threads found.\n" +
    "Check the '" + sheetName + "' sheet.\n\n" +
    "Notice: your own sent emails are in the list.\n" +
    "Currently only pulling 10 emails, for testing.\n" +
    "Module 2 will fix that."
  );
}

// ============================================================
// MODULE 1 END
// ============================================================


// ============================================================
// MENU
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🚀 CRM Training")
    .addItem("Module 1 — Raw Gmail Pull", "level1_RawPull")
    // Module 2 will be added here
    .addToUi();
}
