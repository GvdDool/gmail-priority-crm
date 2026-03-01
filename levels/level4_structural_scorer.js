/**
 * ============================================================
 * 📬 GMAIL PRIORITY CRM — Training Module
 * ============================================================
 * Current module: 4 — Structural Scorer
 * ============================================================
 */

// ============================================================
// MODULE 4 START
// ============================================================

// ============================================================
// MODULE 4: SCORING WITHOUT KEYWORDS
// Concept:  Build a priority score from structural signals only.
//           Instead of guessing intent from words, we measure
//           the shape of the conversation:
//           - How long has it been waiting? (age)
//           - Did a real exchange happen? (depth)
//           - Did you engage before? (reciprocity)
//           - Is it personal or automated? (platform penalty)
//           - Who needs to move next? (type boost)
//
//           This module is fully self-contained — it runs both
//           the inbox scan (MISSED REPLY) and the sent scan
//           (DEAD END, NO REPLY) internally, so it can be run
//           without Module 3 having been run first.
//
// Builds on: level3_MappingForgotten — same three types,
//            now with a score attached to each
// Output:    Ranked_Leads_[date]
// ============================================================

/**
 * KEY CONCEPT: Scoring vs Filtering
 *
 * Filtering (Modules 2-3) is binary — yes or no.
 * Scoring is a spectrum — how much?
 *
 * By assigning weights to structural signals, we can sort
 * 50+ candidates and surface the top 5 without reading
 * a single email body or subject line.
 *
 * The three forgotten types score differently:
 *
 *   MISSED REPLY  — they're waiting on you
 *                   base score from age + depth + reciprocity
 *
 *   DEAD END      — real conversation gone cold, +3 boost
 *                   highest recovery value — you already
 *                   established the relationship
 *
 *   NO REPLY      — you sent, heard nothing, +1 boost
 *                   worth a nudge but lower confidence
 */

// Scoring weights — visible here so they're easy to discuss
// and adjust. Module 5 will move these to the Config tab.
const SCORE_WEIGHTS = {
    AGE_PER_WEEK: 1,   // +1 per week of silence, capped at 4
    AGE_CAP: 4,
    REAL_CONVERSATION: 2,   // thread depth >= 3
    RECIPROCITY: 2,   // you replied at least once
    DEAD_END_BOOST: 3,   // real conversation that went cold
    NO_REPLY_BOOST: 1,   // you sent, heard nothing
    PLATFORM_PENALTY: -3,   // known automated sender domain
    MIN_SCORE: 1,   // discard anything below this
};

const PLATFORM_DOMAINS_L4 = [
    "linkedin.com", "eventbrite.com", "mailchimp.com",
    "substack.com", "github.com", "twitter.com",
    "notifications.google.com"
];

function level4_StructuralScorer() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const myEmail = Session.getActiveUser().getEmail();

    const formattedDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const sheetName = "Ranked_Leads_" + formattedDate;
    const existingSheet = ss.getSheetByName(sheetName);
    if (existingSheet) ss.deleteSheet(existingSheet);
    const sheet = ss.insertSheet(sheetName);

    const headers = ["Score", "Type", "Subject", "Days Since", "Msg Count", "From", "Rationale"];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#f3f3f3");
    sheet.setFrozenRows(1);

    const scoredBlocks = [];

    // ── SEARCH 1: MISSED REPLIES (Inbox) ─────────────────────
    const inboxThreads = GmailApp.search("in:inbox older_than:14d", 0, 50);

    inboxThreads.forEach(thread => {
        const messages = thread.getMessages();
        const lastMessage = messages[messages.length - 1];
        const lastFrom = lastMessage.getFrom().toLowerCase();

        // Must be from them, not us
        if (lastFrom.includes(myEmail.toLowerCase())) return;

        // Real conversation — we replied at least once
        const weReplied = messages.some(m =>
            m.getFrom().toLowerCase().includes(myEmail.toLowerCase())
        );
        if (!weReplied) return;

        const block = scoreThread(thread, messages, lastMessage, myEmail, "MISSED REPLY");
        if (block) scoredBlocks.push(block);
    });

    // ── SEARCH 2: DEAD ENDS + NO REPLY (Sent) ────────────────
    const sentThreads = GmailApp.search("in:sent older_than:7d", 0, 50);

    sentThreads.forEach(thread => {
        const messages = thread.getMessages();
        const lastMessage = messages[messages.length - 1];
        const lastFrom = lastMessage.getFrom().toLowerCase();

        // Must be from us
        if (!lastFrom.includes(myEmail.toLowerCase())) return;

        const theyReplied = messages.some(m =>
            !m.getFrom().toLowerCase().includes(myEmail.toLowerCase())
        );

        const ageInDays = Math.floor(
            (new Date() - lastMessage.getDate()) / (1000 * 60 * 60 * 24)
        );

        // DEAD END: real conversation, 14d+ silence
        if (theyReplied && ageInDays >= 14) {
            const block = scoreThread(thread, messages, lastMessage, myEmail, "DEAD END");
            if (block) scoredBlocks.push(block);
            return;
        }

        // NO REPLY: you sent first, heard nothing, 7d+
        if (!theyReplied && thread.getMessageCount() === 1 && ageInDays >= 7) {
            const block = scoreThread(thread, messages, lastMessage, myEmail, "NO REPLY");
            if (block) scoredBlocks.push(block);
        }
    });

    // Sort by score descending
    scoredBlocks.sort((a, b) => b.score - a.score);

    if (scoredBlocks.length > 0) {
        const rows = scoredBlocks.map(b => [
            b.score, b.type, b.subject, b.days, b.msgCount, b.from, b.rationale, b.threadId
        ]);
        sheet.getRange(2, 1, rows.length, 7).setValues(rows);
    }

    // Colour-code by type so the output is scannable at a glance
    for (let i = 2; i <= scoredBlocks.length + 1; i++) {
        const type = sheet.getRange(i, 2).getValue();
        const rowRange = sheet.getRange(i, 1, 1, 7);
        if (type === "DEAD END") rowRange.setBackground("#fce8e6"); // red tint
        if (type === "MISSED REPLY") rowRange.setBackground("#fef9e7"); // yellow tint
        if (type === "NO REPLY") rowRange.setBackground("#e8f5e9"); // green tint
    }

    sheet.autoResizeColumns(1, 7);
    ss.setActiveSheet(sheet);

    const deadEnds = scoredBlocks.filter(b => b.type === "DEAD END").length;
    const missed = scoredBlocks.filter(b => b.type === "MISSED REPLY").length;
    const noReply = scoredBlocks.filter(b => b.type === "NO REPLY").length;

    SpreadsheetApp.getUi().alert(
        "✅ Module 4 complete.\n\n" +
        "MISSED REPLY:  " + missed + "\n" +
        "DEAD END:      " + deadEnds + "\n" +
        "NO REPLY:      " + noReply + "\n" +
        "──────────────\n" +
        "Total scored:  " + scoredBlocks.length + "\n\n" +
        "Look at the Score column — the highest numbers\n" +
        "should be the emails you most regret missing.\n" +
        "Dead Ends score highest because you already did\n" +
        "the work of starting the conversation.\n\n" +
        "Module 5 will move the scoring weights to your\n" +
        "Config tab so you can tune them without code."
    );
}


// ============================================================
// HELPER: scoreThread()
// Scores a single thread based on structural signals.
// Returns a scored block object, or null if score too low.
// ============================================================
function scoreThread(thread, messages, lastMessage, myEmail, type) {
    const ageInDays = Math.floor(
        (new Date() - lastMessage.getDate()) / (1000 * 60 * 60 * 24)
    );
    const from = lastMessage.getFrom().toLowerCase();

    let score = 0;
    const rationale = [];

    // SIGNAL 1: Age — capped at AGE_CAP weeks
    const agePoints = Math.min(Math.floor(ageInDays / 7), SCORE_WEIGHTS.AGE_CAP);
    if (agePoints > 0) {
        score += agePoints;
        rationale.push("Age +" + agePoints);
    }

    // SIGNAL 2: Real conversation (depth >= 3)
    if (thread.getMessageCount() >= 3) {
        score += SCORE_WEIGHTS.REAL_CONVERSATION;
        rationale.push("Real convo +" + SCORE_WEIGHTS.REAL_CONVERSATION);
    }

    // SIGNAL 3: Reciprocity — you replied at least once
    const weReplied = messages.some(m =>
        m.getFrom().toLowerCase().includes(myEmail.toLowerCase())
    );
    if (weReplied) {
        score += SCORE_WEIGHTS.RECIPROCITY;
        rationale.push("Reciprocity +" + SCORE_WEIGHTS.RECIPROCITY);
    }

    // SIGNAL 4: Type boost
    if (type === "DEAD END") {
        score += SCORE_WEIGHTS.DEAD_END_BOOST;
        rationale.push("Dead end +" + SCORE_WEIGHTS.DEAD_END_BOOST);
    }
    if (type === "NO REPLY") {
        score += SCORE_WEIGHTS.NO_REPLY_BOOST;
        rationale.push("No reply +" + SCORE_WEIGHTS.NO_REPLY_BOOST);
    }

    // SIGNAL 5: Platform penalty
    const isPlatform = PLATFORM_DOMAINS_L4.some(d => from.includes(d));
    if (isPlatform) {
        score += SCORE_WEIGHTS.PLATFORM_PENALTY;
        rationale.push("Platform " + SCORE_WEIGHTS.PLATFORM_PENALTY);
    }

    // Discard if score too low
    if (score < SCORE_WEIGHTS.MIN_SCORE) return null;

    return {
        score,
        type,
        subject: thread.getFirstMessageSubject(),
        days: ageInDays,
        msgCount: thread.getMessageCount(),
        from: lastMessage.getFrom(),
        rationale: rationale.join(", ")
    };
}

// ============================================================
// MODULE 4 END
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
        .addItem("Module 4 — Structural Scorer", "level4_StructuralScorer")
        // Module 5 will be added here
        .addToUi();
}
