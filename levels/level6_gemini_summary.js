/**
 * ============================================================
 * 📬 GMAIL PRIORITY CRM — Training Module
 * ============================================================
 * Current module: 6 — The AI Summarizer & Backlog
 * ============================================================
 */
// ============================================================
// MODULE 6 START
// ============================================================

// ============================================================
// MODULE 6: THE BACKLOG & AI SUMMARISER
// Concept:  The "Work Pump" — Persistent State Management.
//
//           In a professional system, you don't just search
//           every day — you maintain a list. This module
//           introduces the Backlog: a persistent sheet that
//           tracks which threads have been summarised and
//           which ones are stale.
//
//           Daily flow:
//           1. Hygiene   — move Backlog items > 90 days to Archive
//           2. Discovery — get today's scored leads from the
//                          Config_Run sheet (run Module 5 first)
//           3. Dedupe    — skip threads already in Backlog/Archive
//           4. Pump      — take top 5 new leads, summarise with
//                          Gemini, append to Backlog
//
//           Why only 5?
//           API quota: ~20-50 free Gemini calls per day.
//           Focus: you can only action 5-10 leads per day.
//           The pump ensures the system never overwhelms you.
//
// Depends on: Module 5 — getSheetConfig(), runL5Scan(),
//             scoreThreadFromConfigL5()
// Output:    Appends to "Backlog" sheet
//            Archives to "Archived_Backlog" sheet
// ============================================================

/**
 * KEY CONCEPT: AI comes last, not first
 *
 * Modules 1–5 filter and score ~100 threads down to the top
 * leads using pure structural signals. Gemini only sees the
 * survivors — pre-vetted, ranked, and ready to act on.
 *
 * This makes the AI call reliable and cheap:
 *   "What does this specific pre-vetted email need from me?"
 * is a much better question than:
 *   "Which of these 500 emails should I look at?"
 */

/**
 * KEY CONCEPT: The Backlog as a Work Pump
 *
 * The Backlog is not a report — it's a queue.
 * Items enter at the top (NEW) and age out at the bottom (Archive).
 * You work through it daily, updating Status as you go:
 *   NEW       — just added, not yet reviewed
 *   IN PROGRESS — you've started but not finished
 *   DONE      — actioned, will archive after 90 days
 */

function level6_GeminiSummary() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const myEmail = Session.getActiveUser().getEmail();

    // ── 1. LOAD CONFIG ──────────────────────────────────────────
    let config;
    try {
        config = getSheetConfig();
    } catch (e) {
        SpreadsheetApp.getUi().alert("❌ Setup Error: " + e.message);
        return;
    }

    if (!config.gemini_api_key || config.gemini_api_key === "YOUR_API_KEY" || config.gemini_api_key === "") {
        SpreadsheetApp.getUi().alert(
            "❌ Gemini API Key missing.\n\n" +
            "Add your key to the Config tab:\n" +
            "  Setting: Gemini API Key\n" +
            "  Value:   your key from aistudio.google.com"
        );
        return;
    }

    // ── 2. ENSURE BACKLOG + ARCHIVE SHEETS EXIST ───────────────
    let backlogSheet, archiveSheet;
    try {
        backlogSheet = ensureBacklogSheet(ss, "Backlog");
        archiveSheet = ensureBacklogSheet(ss, "Archived_Backlog");
    } catch (e) {
        SpreadsheetApp.getUi().alert("❌ Sheet Error: " + e.message);
        return;
    }

    // ── 3. BACKLOG HYGIENE — move items > 90 days to Archive ───
    const archivedCount = runBacklogHygiene(backlogSheet, archiveSheet);
    if (archivedCount > 0) {
        Logger.log("Hygiene: archived " + archivedCount + " stale leads.");
    }

    // ── 4. DISCOVERY — get today's scored leads ─────────────────
    // Prefer today's Config_Run sheet (Module 5 output) to avoid
    // a redundant Gmail scan. If it doesn't exist, alert and stop.
    let candidates = getLeadsFromTodaySheet(ss);

    if (!candidates) {
        // No Config_Run sheet for today — run the scan directly.
        // This means Module 6 can run standalone without Module 5
        // having been run first. Uses Gmail quota but always works.
        Logger.log("No Config_Run sheet found for today — running L5 scan internally.");
        candidates = runL5Scan(config, myEmail);
    }

    if (candidates.length === 0) {
        SpreadsheetApp.getUi().alert("✅ No priority leads found today. Inbox is clean!");
        return;
    }

    // ── 5. DEDUPLICATION — skip threads already seen ───────────
    // Check both Backlog and Archive to avoid re-summarising
    const existingIds = new Set([
        ...getExistingThreadIds(backlogSheet),
        ...getExistingThreadIds(archiveSheet)
    ]);

    const newLeads = candidates.filter(c => c.threadId && !existingIds.has(c.threadId)).slice(0, 5);

    if (newLeads.length === 0) {
        SpreadsheetApp.getUi().alert(
            "✅ All of today's leads are already in your Backlog or Archive.\n\n" +
            "Run Module 5 again tomorrow for fresh leads."
        );
        return;
    }

    // ── 6. PUMP — summarise top 5 and append to Backlog ────────
    SpreadsheetApp.getUi().alert(
        "Found " + newLeads.length + " new leads to summarise.\n" +
        "Calling Gemini now — approximately " + (newLeads.length * 2) + " seconds.\n\n" +
        "Click OK to continue."
    );

    let successCount = 0;
    let failCount = 0;
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");

    newLeads.forEach(lead => {
        try {
            // Fetch the live thread by ID — more reliable than reading
            // body text from the sheet which may be truncated
            const thread = GmailApp.getThreadById(lead.threadId);
            if (!thread) {
                Logger.log("Thread not found: " + lead.threadId);
                failCount++;
                return;
            }

            const messages = thread.getMessages();

            // Pick the right message to summarise based on type:
            // MISSED REPLY → their last message (what they asked you)
            // DEAD END / NO REPLY → your last message (what you asked them)
            const messageToSummarise = (lead.type === "MISSED REPLY")
                ? messages[messages.length - 1]
                : findMyLastMessage(messages, myEmail);

            const bodySnippet = messageToSummarise.getPlainBody().substring(0, 2000);

            // Context-aware prompt — framing changes based on type
            const context = (lead.type === "MISSED REPLY")
                ? "This person is waiting for a reply from you."
                : "You sent this and have received no response.";

            const prompt =
                "You are a professional assistant reviewing an email on behalf of a consultant.\n" +
                context + "\n\n" +
                "Subject: \"" + lead.subject + "\"\n" +
                "From/To: " + lead.contact + "\n" +
                "Message: \"" + bodySnippet + "\"\n\n" +
                "Respond in exactly this format with no extra text:\n" +
                "SUMMARY: [one sentence — what does this email need from the recipient?]\n" +
                "ACTION: [3-5 words — the concrete next step]\n" +
                "FLAG: [any monetary value or deadline mentioned, or 'None']";

            const response = callGeminiSimple(prompt, config.gemini_api_key);

            const summaryMatch = response.match(/SUMMARY:\s*(.*)/i);
            const actionMatch = response.match(/ACTION:\s*(.*)/i);
            const flagMatch = response.match(/FLAG:\s*(.*)/i);

            const summary = summaryMatch ? summaryMatch[1].trim() : "Summary unavailable";
            const action = actionMatch ? actionMatch[1].trim() : "Review manually";
            const flag = flagMatch ? flagMatch[1].trim() : "None";

            backlogSheet.appendRow([
                today,          // Date Added
                "NEW",          // Status — update manually as you work through it
                lead.score,
                lead.type,
                lead.subject,
                lead.days,
                lead.msgCount,
                lead.contact,
                lead.rationale,
                lead.threadId,  // Column 10 — used for deduplication
                summary,
                action,
                flag            // Revenue/deadline flag — bold if not None
            ]);

            // Bold the flag cell if it contains a real value
            if (flag !== "None" && flag !== "") {
                const lastRow = backlogSheet.getLastRow();
                backlogSheet.getRange(lastRow, 13).setFontWeight("bold").setFontColor("#c0392b");
            }

            successCount++;

        } catch (e) {
            Logger.log("Failed on thread " + lead.threadId + ": " + e.message);
            failCount++;
        }

        // Respect Gemini free tier rate limit (15 req/min)
        // 12.5 seconds = ~4.8 calls per minute, safely below limits
        Utilities.sleep(12500);
    });

    backlogSheet.autoResizeColumns(1, 13);
    ss.setActiveSheet(backlogSheet);

    SpreadsheetApp.getUi().alert(
        "✅ Module 6 complete.\n\n" +
        "Added to Backlog:  " + successCount + " leads\n" +
        (failCount > 0 ? "Failed:            " + failCount + "\n" : "") +
        (archivedCount > 0 ? "Archived (90d+):   " + archivedCount + "\n" : "") +
        "\nOpen the Backlog sheet to review.\n" +
        "Update the Status column as you action each lead:\n" +
        "  NEW → IN PROGRESS → DONE"
    );
}


// ============================================================
// HELPER: getLeadsFromTodaySheet()
// Reads today's Config_Run sheet (Module 5 output).
// Returns null if no sheet exists for today — caller must
// alert the user to run Module 5 first.
// ============================================================
function getLeadsFromTodaySheet(ss) {
    const formattedDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const sheetName = "Config_Run_" + formattedDate;
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) return null;

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    // Read all 8 columns — matches Module 5 header order exactly:
    // Score | Type | Subject | Days Since | Msg Count | Contact | Rationale | Thread ID
    const data = sheet.getRange(2, 1, lastRow - 1, 8).getValues();

    return data
        .filter(row => row[7] && row[7] !== "MISSING") // skip rows with no Thread ID
        .map(row => ({
            score: row[0],
            type: row[1],
            subject: row[2],
            days: row[3],
            msgCount: row[4],
            contact: row[5],
            rationale: row[6],
            threadId: String(row[7]).trim()
        }));
}


// ============================================================
// HELPER: ensureBacklogSheet()
// Creates the sheet with correct headers if it doesn't exist.
// Validates headers if it does — throws if mismatched.
// ============================================================
function ensureBacklogSheet(ss, name) {
    const headers = [
        "Date Added", "Status", "Score", "Type", "Subject",
        "Days Since", "Msg Count", "Contact", "Rationale",
        "Thread ID", "Summary", "Next Action", "Flag"
    ];

    let sheet = ss.getSheetByName(name);

    if (!sheet) {
        sheet = ss.insertSheet(name);
        sheet.appendRow(headers);
        sheet.getRange(1, 1, 1, headers.length)
            .setFontWeight("bold")
            .setBackground("#d9ead3");
        sheet.setFrozenRows(1);
        Logger.log("Created sheet: " + name);
    } else {
        // Validate headers to catch version mismatches early
        const current = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
        const mismatch = headers.some((h, i) => h !== current[i]);
        if (mismatch) {
            throw new Error(
                "Sheet '" + name + "' has mismatched headers.\n" +
                "Expected: " + headers.join(", ") + "\n" +
                "Found:    " + current.join(", ")
            );
        }
    }

    return sheet;
}


// ============================================================
// HELPER: runBacklogHygiene()
// Moves Backlog rows older than 90 days to Archived_Backlog.
// Returns the count of archived rows.
// ============================================================
function runBacklogHygiene(backlogSheet, archiveSheet) {
    const data = backlogSheet.getDataRange().getValues();
    if (data.length < 2) return 0;

    const today = new Date();
    const rowsToArchive = [];
    const rowIndicesToDelete = [];

    // Walk bottom-up so row indices stay valid during deletion
    for (let i = data.length - 1; i >= 1; i--) {
        const dateAdded = new Date(data[i][0]);
        if (isNaN(dateAdded)) continue; // skip rows with invalid dates

        const diffDays = (today - dateAdded) / (1000 * 60 * 60 * 24);
        if (diffDays > 90) {
            rowsToArchive.push(data[i]);
            rowIndicesToDelete.push(i + 1); // convert to 1-based sheet row
        }
    }

    if (rowsToArchive.length === 0) return 0;

    // Write to archive first, then delete from backlog
    // rowsToArchive is in bottom-up order — reverse for chronological append
    const toWrite = rowsToArchive.reverse();
    archiveSheet.getRange(
        archiveSheet.getLastRow() + 1, 1,
        toWrite.length, toWrite[0].length
    ).setValues(toWrite);

    // Delete from backlog — rowIndicesToDelete is already bottom-up
    // so deleting in this order keeps indices valid
    rowIndicesToDelete.forEach(rowIdx => backlogSheet.deleteRow(rowIdx));

    return rowsToArchive.length;
}


// ============================================================
// HELPER: getExistingThreadIds()
// Returns an array of Thread IDs from column 10 of a sheet.
// Used to deduplicate leads already in Backlog or Archive.
// ============================================================
function getExistingThreadIds(sheet) {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];
    return sheet.getRange(2, 10, lastRow - 1, 1).getValues().flat().filter(Boolean);
}


// ============================================================
// HELPER: findMyLastMessage()
// Finds the last message in a thread sent by the user.
// Used for DEAD END and NO REPLY — we summarise what we asked,
// not the silence that followed.
// ============================================================
function findMyLastMessage(messages, myEmail) {
    for (let i = messages.length - 1; i >= 0; i--) {
        if (messages[i].getFrom().toLowerCase().includes(myEmail.toLowerCase())) {
            return messages[i];
        }
    }
    // Fallback — should not happen for DEAD END/NO REPLY types
    return messages[messages.length - 1];
}


// ============================================================
// HELPER: callGeminiSimple()
// Sends a prompt to Gemini and returns the raw text response.
// Throws on API error so the caller can catch and log.
// ============================================================
function callGeminiSimple(prompt, apiKey) {
    const url = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=" + apiKey;

    const response = UrlFetchApp.fetch(url, {
        method: "post",
        contentType: "application/json",
        payload: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }]
        }),
        muteHttpExceptions: true
    });

    const json = JSON.parse(response.getContentText());

    if (json.candidates && json.candidates[0].content && json.candidates[0].content.parts) {
        return json.candidates[0].content.parts[0].text;
    }

    throw new Error("Gemini API error: " + response.getContentText());
}


// ============================================================
// VALIDATION: testGeminiConnection()
// Run this first to confirm your API key works.
// ============================================================
function testGeminiConnection() {
    let config;
    try {
        config = getSheetConfig();
    } catch (e) {
        SpreadsheetApp.getUi().alert("❌ Config tab missing: " + e.message);
        return;
    }

    try {
        const response = callGeminiSimple(
            "Reply with exactly: SUMMARY: Test successful\nACTION: None\nFLAG: None",
            config.gemini_api_key
        );

        const summaryMatch = response.match(/SUMMARY:\s*(.*)/i);
        SpreadsheetApp.getUi().alert(
            summaryMatch
                ? "✅ Gemini connection successful!\n\nResponse: " + summaryMatch[1].trim()
                : "⚠️ Connected but response format unexpected:\n\n" + response
        );
    } catch (e) {
        SpreadsheetApp.getUi().alert(
            "❌ Gemini connection failed.\n\n" + e.message + "\n\n" +
            "Check your API key in the Config tab.\n" +
            "Get a free key at aistudio.google.com"
        );
    }
}

// ============================================================
// MODULE 6 END
// ============================================================


// ============================================================
// MENU — replace your existing onOpen() with this version
// ============================================================
function onOpen() {
    SpreadsheetApp.getUi()
        .createMenu("🚀 CRM Training")
        .addItem("Module 1 — Raw Gmail Pull", "level1_RawPull")
        .addItem("Module 2 — Label & Sender Filter", "level2_LabelFilter")
        .addItem("Module 3 — Mapping Forgotten Emails", "level3_MappingForgotten")
        .addItem("Module 4 — Structural Scorer", "level4_StructuralScorer")
        .addItem("Module 5 — The Config Layer", "level5_DynamicConfig")
        .addSeparator()
        .addItem("🧠 Module 6 — Backlog & AI Summary", "level6_GeminiSummary")
        .addItem("✅ Test Gemini Connection", "testGeminiConnection")
        .addToUi();
}