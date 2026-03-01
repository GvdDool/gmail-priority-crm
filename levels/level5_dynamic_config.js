/**
 * ============================================================
 * 📬 GMAIL PRIORITY CRM — Training Module
 * ============================================================
 * Current module: 5 — The Config Layer
 * ============================================================
 */


/**
 * ============================================================
 * HOW TO ADD MODULE 5 TO YOUR SCRIPT
 * ============================================================
 *
 * STEP 1: Copy everything between the MODULE 5 START and
 *         MODULE 5 END markers below.
 *
 * STEP 2: Paste it ABOVE your onOpen() function.
 *
 * STEP 3: REPLACE your existing onOpen() with the updated 
 *         version at the bottom of this file.
 *
 * STEP 4: Create a new tab in your Google Sheet named 'Config'.
 *         Paste the configuration headers and values from the
 *         templates/Config_tab_template.csv file.
 *
 * STEP 5: Save and reload your sheet.
 * ============================================================
 */


// ============================================================
// MODULE 5 START
// ============================================================

// ============================================================
// MODULE 5: THE CONFIG LAYER
// Concept:  Code is HOW. Data is WHAT.
//
//           Every hardcoded value in Module 4 — thresholds,
//           weights, domain lists — is now a row in the Config
//           tab. Change "14" to "7" in the sheet and the whole
//           system recalibrates without touching the code.
//
//           This is the bridge between "a script" and "a product".
//
// Builds on: level4_StructuralScorer — identical scoring logic,
//            all thresholds now read from Config tab
// Output:    Config_Run_[date]
// ============================================================

/**
 * KEY CONCEPT: Separation of Concerns
 *
 * Code answers HOW: "compare age against a threshold"
 * Data answers WHAT: "the threshold is 14 days"
 *
 * By separating these, a non-coder can tune the CRM just
 * by editing a spreadsheet cell. The getSheetConfig() helper
 * reads the Config tab once and returns a clean object —
 * every function reads from that object, never the sheet again.
 */

function level5_DynamicConfig() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const myEmail = Session.getActiveUser().getEmail();

    // ── LOAD CONFIG FIRST ──────────────────────────────────────
    let config;
    try {
        config = getSheetConfig();
    } catch (e) {
        SpreadsheetApp.getUi().alert(
            "❌ Setup Error: " + e.message + "\n\n" +
            "Please create a 'Config' tab using the layout\n" +
            "described in the comments at the top of Module 5."
        );
        return;
    }

    // ── SETUP OUTPUT SHEET ─────────────────────────────────────
    const formattedDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const sheetName = "Config_Run_" + formattedDate;
    const existingSheet = ss.getSheetByName(sheetName);
    if (existingSheet) ss.deleteSheet(existingSheet);
    const sheet = ss.insertSheet(sheetName);

    // Thread ID in column 8 — used by Module 6 to look up threads
    const headers = ["Score", "Type", "Subject", "Days Since", "Msg Count", "Contact", "Rationale", "Thread ID"];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#f3f3f3");
    sheet.setFrozenRows(1);

    const scoredBlocks = runL5Scan(config, myEmail);

    if (scoredBlocks.length > 0) {
        const rows = scoredBlocks.map(b => [
            b.score, b.type, b.subject, b.days, b.msgCount, b.contact, b.rationale, b.threadId
        ]);
        sheet.getRange(2, 1, rows.length, 8).setValues(rows);
    }

    // Colour-code by type
    for (let i = 2; i <= scoredBlocks.length + 1; i++) {
        const type = sheet.getRange(i, 2).getValue();
        const rowRange = sheet.getRange(i, 1, 1, 8);
        if (type === "DEAD END") rowRange.setBackground("#fce8e6");
        if (type === "MISSED REPLY") rowRange.setBackground("#fef9e7");
        if (type === "NO REPLY") rowRange.setBackground("#e8f5e9");
    }

    sheet.autoResizeColumns(1, 8);
    ss.setActiveSheet(sheet);

    const deadEnds = scoredBlocks.filter(b => b.type === "DEAD END").length;
    const missed = scoredBlocks.filter(b => b.type === "MISSED REPLY").length;
    const noReply = scoredBlocks.filter(b => b.type === "NO REPLY").length;

    SpreadsheetApp.getUi().alert(
        "✅ Module 5 complete.\n\n" +
        "MISSED REPLY:  " + missed + "\n" +
        "DEAD END:      " + deadEnds + "\n" +
        "NO REPLY:      " + noReply + "\n" +
        "──────────────\n" +
        "Total scored:  " + scoredBlocks.length + "\n\n" +
        "💡 Try this: change 'Score dead end boost' in the\n" +
        "Config tab from 3 to 5, then run Module 5 again.\n" +
        "Dead Ends will rise — without touching the code."
    );
}


// ============================================================
// CORE: runL5Scan()
// The "Brain" of the CRM. Scans Inbox and Sent for high-value
// leads. Returns an array of scored objects.
// Used by both Module 5 and Module 6.
// ============================================================
function runL5Scan(config, myEmail) {
    const scoredBlocks = [];
    const archivedQuery = " -label:Archived"; // Exclude manually archived threads

    // ── SEARCH 1: MISSED REPLIES (Inbox) ─────────────────────
    const inboxQuery = "in:inbox older_than:" + config.forgotten_threshold_days +
        "d newer_than:" + config.days_to_scan + "d" + archivedQuery;
    const inboxThreads = GmailApp.search(inboxQuery, 0, config.max_results_level_5);

    inboxThreads.forEach(thread => {
        const messages = thread.getMessages();
        const lastMessage = messages[messages.length - 1];
        const from = lastMessage.getFrom().toLowerCase();
        const subject = thread.getFirstMessageSubject().toLowerCase();

        if (from.includes(myEmail.toLowerCase())) return;
        if (config.skip_strings.some(s => from.includes(s))) return;
        if (config.skip_header_strings.some(s => subject.includes(s))) return;

        const labels = thread.getLabels().map(l => l.getName());
        if (config.junk_label_name && labels.includes(config.junk_label_name)) return;

        const weReplied = messages.some(m =>
            m.getFrom().toLowerCase().includes(myEmail.toLowerCase())
        );
        if (!weReplied) return;

        const block = scoreThreadFromConfigL5(thread, messages, lastMessage, myEmail, "MISSED REPLY", config);
        if (block) scoredBlocks.push(block);
    });

    // ── SEARCH 2: DEAD ENDS + NO REPLY (Sent) ────────────────
    const sentQuery = "in:sent older_than:" + config.no_reply_threshold_days +
        "d newer_than:" + config.days_to_scan + "d" + archivedQuery;
    const sentThreads = GmailApp.search(sentQuery, 0, config.max_results_level_5);

    sentThreads.forEach(thread => {
        const messages = thread.getMessages();
        const lastMessage = messages[messages.length - 1];
        const from = lastMessage.getFrom().toLowerCase();
        const subject = thread.getFirstMessageSubject().toLowerCase();

        if (!from.includes(myEmail.toLowerCase())) return;

        const firstFrom = messages[0].getFrom().toLowerCase();
        if (config.skip_strings.some(s => firstFrom.includes(s))) return;
        if (config.skip_header_strings.some(s => subject.includes(s))) return;

        const theyReplied = messages.some(m =>
            !m.getFrom().toLowerCase().includes(myEmail.toLowerCase())
        );
        const ageInDays = Math.floor(
            (new Date() - lastMessage.getDate()) / (1000 * 60 * 60 * 24)
        );

        if (theyReplied && ageInDays >= config.forgotten_threshold_days) {
            const block = scoreThreadFromConfigL5(thread, messages, lastMessage, myEmail, "DEAD END", config);
            if (block) scoredBlocks.push(block);
            return;
        }

        if (!theyReplied && thread.getMessageCount() === 1 && ageInDays >= config.no_reply_threshold_days) {
            const block = scoreThreadFromConfigL5(thread, messages, lastMessage, myEmail, "NO REPLY", config);
            if (block) scoredBlocks.push(block);
        }
    });

    return scoredBlocks.sort((a, b) => b.score - a.score);
}


// ============================================================
// HELPER: scoreThreadFromConfigL5()
// Scores a single thread using values from the config object.
// Named L5 to avoid conflicts with other module versions.
// Called directly by Module 6 — do not rename.
// ============================================================
function scoreThreadFromConfigL5(thread, messages, lastMessage, myEmail, type, config) {
    const ageInDays = Math.floor(
        (new Date() - lastMessage.getDate()) / (1000 * 60 * 60 * 24)
    );
    const from = lastMessage.getFrom().toLowerCase();

    let score = 0;
    const rationale = [];

    // SIGNAL 1: Age — capped at score_age_cap weeks
    const agePoints = Math.min(Math.floor(ageInDays / 7), config.score_age_cap);
    if (agePoints > 0) {
        score += agePoints * config.score_age_per_week;
        rationale.push("Age +" + (agePoints * config.score_age_per_week));
    }

    // SIGNAL 2: Real conversation — depth >= min thread depth
    if (thread.getMessageCount() >= config.min_thread_depth) {
        score += config.score_real_conversation;
        rationale.push("Real convo +" + config.score_real_conversation);
    }

    // SIGNAL 3: Reciprocity — you replied at least once
    const weReplied = messages.some(m =>
        m.getFrom().toLowerCase().includes(myEmail.toLowerCase())
    );
    if (weReplied) {
        score += config.score_reciprocity;
        rationale.push("Reciprocity +" + config.score_reciprocity);
    }

    // SIGNAL 4: Type boost — from Config
    if (type === "DEAD END") {
        score += config.score_dead_end_boost;
        rationale.push("Dead end +" + config.score_dead_end_boost);
    }
    if (type === "NO REPLY") {
        score += config.score_no_reply_boost;
        rationale.push("No reply +" + config.score_no_reply_boost);
    }

    // SIGNAL 5: Platform penalty — from Config
    const isPlatform = config.platform_domains.some(d => from.includes(d));
    if (isPlatform) {
        score += config.score_platform_penalty;
        rationale.push("Platform " + config.score_platform_penalty);
    }

    if (score < config.min_score_threshold) return null;

    return {
        score,
        type,
        subject: thread.getFirstMessageSubject(),
        days: ageInDays,
        msgCount: thread.getMessageCount(),
        contact: (type === "MISSED REPLY") ? lastMessage.getFrom() : (lastMessage.getTo() || lastMessage.getFrom()),
        rationale: rationale.join(", "),
        threadId: thread.getId() || "MISSING"
    };
}


// ============================================================
// HELPER: getSheetConfig()
// Reads the Config tab row by row.
// Column A = setting name, Column B = value.
// Returns a flat object with underscore keys.
// Used by Module 5 and Module 6 — defined once here.
// ============================================================
function getSheetConfig() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Config");
    if (!sheet) {
        throw new Error(
            "Missing 'Config' tab.\n" +
            "Please create it using the layout described\n" +
            "in the comments at the top of Module 5."
        );
    }

    const data = sheet.getDataRange().getValues();

    // Safe defaults — prevents crashes if a row is missing from Config
    const config = {
        days_to_scan: 45,
        min_thread_depth: 3,
        forgotten_threshold_days: 14,
        no_reply_threshold_days: 7,
        max_results: 25,
        skip_strings: [],
        skip_header_strings: [],
        junk_label_name: "Junk",
        min_score_threshold: 4,
        platform_domains: [],
        max_results_level_1: 10,
        max_results_level_2: 25,
        max_results_level_3: 100,
        max_results_level_4: 150,
        max_results_level_5: 499,
        score_age_per_week: 1,
        score_age_cap: 4,
        score_real_conversation: 2,
        score_reciprocity: 2,
        score_dead_end_boost: 3,
        score_no_reply_boost: 1,
        score_platform_penalty: -3,
        gemini_api_key: ""
    };

    const LIST_KEYS = ["skip strings", "skip header strings", "platform domains"];

    for (let i = 1; i < data.length; i++) {
        const setting = String(data[i][0]).trim();
        const value = data[i][1];
        if (!setting) continue;

        // Strip special characters, then spaces to underscores
        // "Forgotten threshold (days)" → "forgotten_threshold_days"
        // "Score dead end boost"       → "score_dead_end_boost"
        const key = setting.toLowerCase().replace(/[^a-z0-9\s]/g, '').replace(/\s+/g, "_");

        if (LIST_KEYS.includes(setting.toLowerCase())) {
            config[key] = String(value).split(",").map(s => s.trim().toLowerCase()).filter(Boolean);
        } else if (value !== "" && !isNaN(value)) {
            config[key] = Number(value);
        } else {
            config[key] = String(value).trim();
        }
    }

    return config;
}

// ============================================================
// MODULE 5 END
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
        // Module 6 will be added here
        .addToUi();
}