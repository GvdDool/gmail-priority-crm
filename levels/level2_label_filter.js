/**
 * ============================================================
 * 📬 GMAIL PRIORITY CRM — Training Module
 * ============================================================
 * Current module: 2 — Label & Sender Filter
// ============================================================
// MODULE 2: THE PRE-FILTER
// Concept:  Two cheap, reliable gates before any serious logic.
//
//           Gate 1 — Label inspection
//           Gmail applies "system" labels (Spam, Junk, Trash)
//           automatically. We skip those — UNLESS you have also
//           applied a custom label, which is your "vouch" that
//           this thread is worth keeping.
//
//           Gate 2 — The "ball in your court" check
//           We only want threads where THEY spoke last.
//           If we spoke last, the thread is either in progress
//           or a dead end — handled in a later module.
//
// Builds on: level1_RawPull — same search, smarter filtering
// Output:    Filtered_Leads_[date] (replaces previous if re-run)
// ============================================================
// Copy the code below and paste it over the menu block your 
// existing onOpen(); this will keep your existing code and menu 
// items for level 1 and add the functionality for level 2. We
// will repeat this process for each module.
// ============================================================

/**
 * KEY CONCEPT: return inside forEach
 *
 * In a forEach loop, return does NOT exit the whole function.
 * It acts as "skip this thread and move to the next one."
 * This is the standard pattern for building filter pipelines:
 *
 *   if (shouldSkip) return;   ← skip
 *   // only threads that passed all gates reach this line
 */

/**
 * KEY CONCEPT: Session.getActiveUser().getEmail()
 *
 * We never hardcode the user's email address.
 * This makes the script portable — anyone can use it from
 * GitHub without editing the code.
 */

function level2_LabelFilter() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const myEmail = Session.getActiveUser().getEmail();

    // Same date-based naming pattern as Module 1
    // Delete and recreate if it already exists from a previous run
    const formattedDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const sheetName = "Filtered_Leads_" + formattedDate;
    const existingSheet = ss.getSheetByName(sheetName);
    if (existingSheet) ss.deleteSheet(existingSheet);
    const sheet = ss.insertSheet(sheetName);

    // Wider window than Module 1 — 14 days to surface more candidates
    const query = "newer_than:14d";
    const threads = GmailApp.search(query, 0, 100);

    // Headers — note the "Reason" column: makes the filter logic visible
    const headers = ["Subject", "Message Count", "Labels", "Last Message From", "Reason for Keeping"];
    sheet.appendRow(headers);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#f3f3f3");
    sheet.setFrozenRows(1);

    // Counters — we report these in the summary alert
    // so the reader can see how much each gate removes
    let junkCount = 0;
    let sentCount = 0;
    let kept = 0;

    threads.forEach(thread => {
        const labels = thread.getLabels().map(l => l.getName());
        const messages = thread.getMessages();
        const lastMessage = messages[messages.length - 1];
        const from = lastMessage.getFrom();

        // ── GATE 1: Label inspection ─────────────────────────────
        // System labels Gmail applies automatically
        const SYSTEM_LABELS = ["Spam", "Junk E-mail", "Trash"];

        // Gmail's auto-category labels use the "CATEGORY_" prefix in the API
        // e.g. CATEGORY_PROMOTIONS, CATEGORY_SOCIAL, CATEGORY_UPDATES
        // We treat these as system-level noise, same as Spam/Junk
        const hasSystemLabel = labels.some(l =>
            SYSTEM_LABELS.includes(l) || l.startsWith("CATEGORY_")
        );

        // A "human label" is any label YOU created — not a system one
        // If you labelled it, you vouched for it
        const hasHumanLabel = labels.some(l =>
            !SYSTEM_LABELS.includes(l) && !l.startsWith("CATEGORY_")
        );

        if (hasSystemLabel && !hasHumanLabel) {
            Logger.log("Gate 1 — Skipping junk: " + thread.getFirstMessageSubject());
            junkCount++;
            return; // ← "skip, next thread"
        }

        // ── GATE 2: Ball in your court ───────────────────────────
        // If the last message is from us, we spoke last.
        // This thread is either in progress or a dead end.
        // Module 3 (Forgotten Emails) will handle dead ends separately.
        if (from.toLowerCase().includes(myEmail.toLowerCase())) {
            Logger.log("Gate 2 — Skipping (I replied last): " + thread.getFirstMessageSubject());
            sentCount++;
            return; // ← "skip, next thread"
        }

        // ── PASSED BOTH GATES ────────────────────────────────────
        // Determine the "Reason for Keeping" for the audit column
        let reason;
        if (hasHumanLabel && hasSystemLabel) {
            reason = "Human vouched (overrides system label)";
        } else if (hasHumanLabel) {
            reason = "Human label applied";
        } else if (labels.length === 0) {
            reason = "No labels — clean inbox";
        } else {
            reason = "Natural inbox";
        }

        sheet.appendRow([
            thread.getFirstMessageSubject(),
            thread.getMessageCount(),
            labels.join(", ") || "(none)", // visible for debugging
            from,
            reason
        ]);
        kept++;
    });

    ss.setActiveSheet(sheet);

    // Summary alert — makes the filter pipeline visible
    // The reader can see exactly how much each gate removed
    SpreadsheetApp.getUi().alert(
        "✅ Module 2 complete.\n\n" +
        "Started with:          " + threads.length + " threads\n" +
        "Gate 1 removed (junk): " + junkCount + "\n" +
        "Gate 2 removed (sent): " + sentCount + "\n" +
        "──────────────────────\n" +
        "Remaining:             " + kept + " threads\n\n" +
        "You will notice newsletters and notifications are still\n" +
        "in the list. Module 3 will address that by looking at\n" +
        "thread depth and sender patterns."
    );
}

// ============================================================
// MODULE 2 END
// ============================================================


// ============================================================
// MENU — replace your existing onOpen() with this version
// ============================================================
function onOpen() {
    SpreadsheetApp.getUi()
        .createMenu("🚀 CRM Training")
        .addItem("Module 1 — Raw Gmail Pull", "level1_RawPull")
        .addItem("Module 2 — Label & Sender Filter", "level2_LabelFilter")
        // Module 3 will be added here
        .addToUi();
}
