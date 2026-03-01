/**
 * ============================================================
 * 📬 GMAIL PRIORITY CRM — Training Module
 * ============================================================
 * Current module: 3 — Mapping Forgotten Emails (Inbox + Sent)
 * ============================================================
 */


// ============================================================
// MODULE 3: MAPPING FORGOTTEN EMAILS (INBOX + SENT)
// Concept:  The "forgotten email" problem requires two searches.
//
//           Search 1 — Missed Replies (Inbox)
//           They spoke last. You never answered.
//           The email is sitting in your inbox, aging.
//
//           Search 2 — Dead Ends (Sent)
//           You spoke last. They never replied.
//           These don't appear in any inbox scan — they're
//           quietly aging in Sent, invisible to most tools.
//
//           Thread depth separates real conversations from
//           noise: notifications rarely make it past 2 messages.
//
// Builds on: level2_LabelFilter — same gate logic
// Output:    Forgotten_Leads_[date]
// Feeds into: level4_StructuralScorer via the Type column
// ============================================================

/**
 * KEY CONCEPT: The Sent folder is part of your CRM
 *
 * Most inbox tools only look at received mail.
 * Dead Ends — threads where you followed up and they went
 * silent — are often the highest value because you already
 * decided this was worth your time. You just got no answer.
 *
 * An example:
 *   - You sent Feb 10th
 *   - there was at least one reply before (real conversation)
 *   - 18 days of silence since your last message
 *   → Classic dead end. Needs a follow-up nudge.
 */

/**
 * KEY CONCEPT: theyReplied vs messageCount
 *
 * thread.getMessageCount() >= 2 is not enough to confirm
 * a real conversation — you might have sent two messages
 * yourself with no reply at all (cold outreach follow-up).
 *
 * The reliable check is:
 *   messages.some(m => !m.getFrom().includes(myEmail))
 *
 * This confirms at least one message came from the other side,
 * proving a real exchange happened.
 */

function level3_MappingForgotten() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const myEmail = Session.getActiveUser().getEmail();

    const formattedDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const sheetName = "Forgotten_Leads_" + formattedDate;
    const existingSheet = ss.getSheetByName(sheetName);
    if (existingSheet) ss.deleteSheet(existingSheet);
    const sheet = ss.insertSheet(sheetName);

    // Type column is carried forward into Module 4 scoring
    // MISSED REPLY → they have last word → ball in your court
    // DEAD END     → you have last word → follow-up needed
    const headers = ["Type", "Subject", "Msg Count", "Days Since", "Last From", "Snippet"];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#f3f3f3");
    sheet.setFrozenRows(1);

    let missedCount = 0;
    let deadEndCount = 0;
    let noReplyCount = 0;

    // ── SEARCH 1: MISSED REPLIES ──────────────────────────────
    // Note: no -in:sent here — that would exclude threads where
    // you replied previously but they have the last word now.
    // The lastMessage.getFrom() check handles this correctly.
    const inboxQuery = "in:inbox older_than:14d";
    const inboxThreads = GmailApp.search(inboxQuery, 0, 50);

    inboxThreads.forEach(thread => {
        // Gate 1: Real conversation — we replied at least once (depth >= 3)
        // This separates genuine threads from cold inbound emails
        if (thread.getMessageCount() < 3) return;

        const messages = thread.getMessages();
        const lastMessage = messages[messages.length - 1];
        const lastFrom = lastMessage.getFrom().toLowerCase();

        // Gate 2: They spoke last — not us
        if (lastFrom.includes(myEmail.toLowerCase())) return;

        const ageInDays = Math.floor(
            (new Date() - lastMessage.getDate()) / (1000 * 60 * 60 * 24)
        );

        sheet.appendRow([
            "MISSED REPLY",
            thread.getFirstMessageSubject(),
            thread.getMessageCount(),
            ageInDays,
            lastMessage.getFrom(),
            lastMessage.getPlainBody().substring(0, 80).replace(/\n/g, " ")
        ]);
        missedCount++;
    });

    // ── SEARCH 2: DEAD ENDS + NO REPLY ──────────────────────
    // Both live in Sent — invisible to inbox scans.
    //
    // DEAD END:  you sent last, they replied before but went silent
    // NO REPLY:  you sent, they never responded at all (count === 1)
    //
    // NO REPLY uses a shorter threshold (7d) — a week of silence
    // on a sent email is already worth a nudge.
    const sentQuery = "in:sent older_than:7d";
    const sentThreads = GmailApp.search(sentQuery, 0, 50);

    sentThreads.forEach(thread => {
        const messages = thread.getMessages();
        const lastMessage = messages[messages.length - 1];
        const lastFrom = lastMessage.getFrom().toLowerCase();

        // Gate: We sent last
        if (!lastFrom.includes(myEmail.toLowerCase())) return;

        const theyReplied = messages.some(m =>
            !m.getFrom().toLowerCase().includes(myEmail.toLowerCase())
        );

        const ageInDays = Math.floor(
            (new Date() - lastMessage.getDate()) / (1000 * 60 * 60 * 24)
        );

        // ── DEAD END ──────────────────────────────────────────
        // Real conversation that went cold — they replied before
        // but haven't responded since your last message (14d+)
        if (theyReplied && ageInDays >= 14) {
            sheet.appendRow([
                "DEAD END",
                thread.getFirstMessageSubject(),
                thread.getMessageCount(),
                ageInDays,
                lastMessage.getFrom(),
                lastMessage.getPlainBody().substring(0, 80).replace(/\n/g, " ")
            ]);
            deadEndCount++;
            return;
        }

        // ── NO REPLY ──────────────────────────────────────────
        // You sent, heard nothing at all (messageCount === 1, 7d+)
        // Lower value than a dead end but worth surfacing
        if (!theyReplied && thread.getMessageCount() === 1 && ageInDays >= 7) {
            sheet.appendRow([
                "NO REPLY",
                thread.getFirstMessageSubject(),
                thread.getMessageCount(),
                ageInDays,
                lastMessage.getFrom(),
                lastMessage.getPlainBody().substring(0, 80).replace(/\n/g, " ")
            ]);
            noReplyCount++;
        }
    });

    // Sort by Days Since descending — oldest forgotten first
    // Skip header row (row 1), sort from row 2 onwards
    const dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length);
    dataRange.sort({ column: 4, ascending: false });

    sheet.autoResizeColumns(1, headers.length);
    ss.setActiveSheet(sheet);

    SpreadsheetApp.getUi().alert(
        "✅ Module 3 complete.\n\n" +
        "MISSED REPLY (Inbox):  " + missedCount + "\n" +
        "DEAD END (Sent):       " + deadEndCount + "\n" +
        "NO REPLY (Sent):       " + noReplyCount + "\n" +
        "──────────────────────\n" +
        "Total forgotten:       " + (missedCount + deadEndCount + noReplyCount) + "\n\n" +
        "The Type column tells you who needs to move next:\n" +
        "  MISSED REPLY → you owe them a reply\n" +
        "  DEAD END     → they owe you a reply\n" +
        "  NO REPLY     → they never responded at all\n\n" +
        "Module 4 will score these — Dead Ends from real\n" +
        "conversations will score highest."
    );
}

// ============================================================
// MODULE 3 END
// ============================================================


// ============================================================
// MENU
// ============================================================
function onOpen() {
    SpreadsheetApp.getUi()
        .createMenu("🚀 CRM Training")
        .addItem("Module 1 — Raw Gmail Pull", "level1_RawPull")
        .addItem("Module 2 — Label & Sender Filter", "level2_LabelFilter")
        .addItem("Module 3 — Mapping Forgotten Emails", "level3_MappingForgotten")
        // Module 4 will be added here
        .addToUi();
}
