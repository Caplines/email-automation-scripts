/**
 * EMAIL TRACKER SYSTEM FOR GOOGLE SHEETS - USER CONTROLLED SUBJECTS
 * Created by: Senior Fullstack Developer
 *
 * SETUP INSTRUCTIONS:
 * 1. Create a new Google Sheet
 * 2. Go to Extensions > Apps Script
 * 3. Replace the default code with this script
 * 4. Save and authorize the script
 * 5. Run setupSheet() once to initialize
 * 6. Add email subjects you want to track in column B
 * 7. Use "Email Tracker" menu to track emails
 * 8. Customize settings in CONFIG sheet
 */

// ================================
// CONFIGURATION
// ================================
const DEFAULT_CONFIG = {
  SHEET_NAME: "Email Tracker",
  CONFIG_SHEET_NAME: "CONFIG",
  REPORT_SHEET_NAME: "Your Email Report",
  TIME_TRIGGER_HOURS: 6,
  MAX_RESULTS: 50, // Max emails to fetch per subject
  DAYS_THRESHOLD: 2, // Days after which follow-up is considered missing
};

// Dynamic configuration - reads from CONFIG sheet or uses defaults
function getConfig() {
  try {
    const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(
      DEFAULT_CONFIG.CONFIG_SHEET_NAME
    );
    if (!configSheet) {
      Logger.log("CONFIG sheet not found, using default values");
      return DEFAULT_CONFIG;
    }

    // Read configuration values from the CONFIG sheet
    const configData = configSheet.getRange("B2:B4").getValues(); // B2=TIME_TRIGGER_HOURS, B3=MAX_RESULTS, B4=DAYS_THRESHOLD

    const config = {
      SHEET_NAME: DEFAULT_CONFIG.SHEET_NAME,
      CONFIG_SHEET_NAME: DEFAULT_CONFIG.CONFIG_SHEET_NAME,
      REPORT_SHEET_NAME: DEFAULT_CONFIG.REPORT_SHEET_NAME,
      TIME_TRIGGER_HOURS: configData[0][0] || DEFAULT_CONFIG.TIME_TRIGGER_HOURS,
      MAX_RESULTS: configData[1][0] || DEFAULT_CONFIG.MAX_RESULTS,
      DAYS_THRESHOLD: configData[2][0] || DEFAULT_CONFIG.DAYS_THRESHOLD,
    };

    Logger.log(
      `Using config: TIME_TRIGGER_HOURS=${config.TIME_TRIGGER_HOURS}, MAX_RESULTS=${config.MAX_RESULTS}, DAYS_THRESHOLD=${config.DAYS_THRESHOLD}`
    );
    return config;
  } catch (error) {
    Logger.log(
      "Error reading CONFIG sheet: " +
        error.toString() +
        ", using default values"
    );
    return DEFAULT_CONFIG;
  }
}

// Column mapping
const COLUMNS = {
  SR_NO: 1, // A
  EMAIL_SUBJECT: 2, // B - USER INPUTS SUBJECTS HERE
  EMAIL_THREAD_ID: 3, // C
  START_DATE: 4, // D
  LAST_REPLY_DATE: 5, // E
  LAST_FOLLOWUP_BY: 6, // F
  FOLLOWUP_MISSING: 7, // G
  MISSING_DAYS: 8, // H
  EMAIL_STATUS: 9, // I
  PRIORITY: 10, // J
  NOTES: 11, // K
};

// ================================
// MAIN FUNCTIONS
// ================================

/**
 * Initial setup function - run this once
 */
function setupSheet() {
  try {
    Logger.log("Starting setupSheet...");

    // Create CONFIG sheet first with default values
    Logger.log("Creating CONFIG sheet...");
    createConfigSheet();

    // Get the main tracking sheet (this will now work since CONFIG exists)
    Logger.log("Creating Email Tracker sheet...");
    const sheet = getOrCreateSheet();

    // Setup the main tracking sheet
    Logger.log("Setting up headers...");
    setupHeaders(sheet);

    Logger.log("Adding sample subjects...");
    addSampleSubjects(sheet);

    // Add custom menu
    Logger.log("Adding custom menu...");
    addCustomMenu();

    Logger.log("Email Tracker setup completed successfully!");

    // Show success message with better error handling
    try {
      SpreadsheetApp.getUi().alert(
        "Setup Complete",
        "Email Tracker has been set up successfully!\n\n" +
          "Two sheets created:\n" +
          "• Email Tracker - Main tracking sheet\n" +
          "• CONFIG - Settings customization\n\n" +
          "Next steps:\n" +
          "1. Check the CONFIG sheet to adjust settings\n" +
          "2. Add email subjects you want to track in column B\n" +
          '3. Use "Email Tracker" menu → "Track My Emails"\n' +
          "4. Set up automatic tracking with setupTimeTrigger()",
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (uiError) {
      Logger.log("UI alert error (non-critical): " + uiError.toString());
    }
  } catch (error) {
    Logger.log("Error in setupSheet: " + error.toString());
    console.error("Setup error:", error);

    try {
      SpreadsheetApp.getUi().alert(
        "Setup Error",
        "Error during setup: " +
          error.toString() +
          "\n\nCheck the execution logs for more details.",
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (uiError) {
      Logger.log("Could not show error dialog: " + uiError.toString());
    }
  }
}

/**
 * Main email tracking function - tracks based on subjects in column B
 */
function trackEmails() {
  try {
    Logger.log("Starting email tracking...");

    const config = getConfig(); // Get dynamic configuration
    const sheet = getOrCreateSheet();
    const subjectsToTrack = getSubjectsFromSheet(sheet);

    if (subjectsToTrack.length === 0) {
      Logger.log(
        "No subjects found to track. Please add subjects in column B."
      );
      SpreadsheetApp.getUi().alert(
        "No Subjects Found",
        "Please add email subjects you want to track in column B (Email Subject column)",
        SpreadsheetApp.getUi().Button.OK
      );
      return;
    }

    Logger.log(
      `Found ${subjectsToTrack.length} subjects to track: ${subjectsToTrack
        .map((s) => s.subject)
        .join(", ")}`
    );
    Logger.log(
      `Using config: MAX_RESULTS=${config.MAX_RESULTS}, DAYS_THRESHOLD=${config.DAYS_THRESHOLD}`
    );

    let totalProcessed = 0;
    let totalUpdated = 0;

    // Process each subject
    for (const subjectData of subjectsToTrack) {
      const result = processEmailSubject(sheet, subjectData, config);
      totalProcessed += result.processed;
      totalUpdated += result.updated;
    }

    // Update last tracking time
    updateLastTrackingTime(sheet);

    // Apply borders to all data rows - NEW FEATURE
    applyBordersToDataRows(sheet);

    // Update CONFIG sheet current values
    try {
      const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(
        config.CONFIG_SHEET_NAME
      );
      if (configSheet) {
        updateConfigCurrentValues(configSheet);
      }
    } catch (configError) {
      Logger.log("Error updating CONFIG sheet: " + configError.toString());
    }

    const message = `Email tracking completed!\nProcessed: ${totalProcessed} emails\nUpdated: ${totalUpdated} entries\nUsing: ${config.DAYS_THRESHOLD} day threshold, max ${config.MAX_RESULTS} results`;
    Logger.log(message);

    // Show success message if run manually
    try {
      SpreadsheetApp.getUi().alert(
        "Tracking Complete",
        message,
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (e) {
      // Ignore UI errors when run by trigger
      Logger.log("UI alert skipped (likely triggered automatically)");
    }
  } catch (error) {
    Logger.log("Error in trackEmails: " + error.toString());
    console.error(error);

    try {
      SpreadsheetApp.getUi().alert(
        "Error",
        "Error during tracking: " + error.toString(),
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (e) {
      // Ignore UI errors when run by trigger
    }
  }
}

/**
 * Process emails for a specific subject
 */
function processEmailSubject(sheet, subjectData, config) {
  const { subject, rowIndex } = subjectData;
  let processed = 0;
  let updated = 0;

  try {
    // Search for emails with this subject
    const searchQuery = `subject:"${subject}"`;
    Logger.log(`Searching for: ${searchQuery}`);

    const threads = GmailApp.search(searchQuery, 0, config.MAX_RESULTS);
    Logger.log(`Found ${threads.length} threads for subject: ${subject}`);

    if (threads.length === 0) {
      // Update row to show no emails found
      updateRowWithNoEmails(sheet, rowIndex, subject);
      return { processed: 0, updated: 1 };
    }

    // Get the most relevant thread (usually the first one)
    const thread = threads[0];
    const messages = thread.getMessages();

    if (messages.length > 0) {
      const firstMessage = messages[0];
      const lastMessage = messages[messages.length - 1];

      // Update the row with email data
      updateRowWithEmailData(
        sheet,
        rowIndex,
        thread,
        firstMessage,
        lastMessage,
        subject,
        config
      );
      processed = messages.length;
      updated = 1;
    }
  } catch (error) {
    Logger.log(`Error processing subject "${subject}": ${error.toString()}`);

    // Get existing manual notes for error case too
    const existingNotes =
      sheet.getRange(rowIndex, COLUMNS.NOTES).getValue() || "";
    const isAutoNote =
      existingNotes.includes("Error:") ||
      existingNotes.includes("Sample -") ||
      existingNotes === "";

    let errorNotes = "";
    if (!isAutoNote) {
      const manualPart = existingNotes.split("\n")[0];
      errorNotes = manualPart + "\n";
    }

    errorNotes += `❌ Error: ${error.toString()}\n`;
    errorNotes += `🕒 Error Time: ${new Date().toLocaleString()}`;

    // Update row with error status
    sheet.getRange(rowIndex, COLUMNS.NOTES).setValue(errorNotes);
  }

  return { processed, updated };
}

// ================================
// UTILITY FUNCTIONS
// ================================

/**
 * Get or create the tracking sheet
 */
function getOrCreateSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  // Try to get config, but fallback to default sheet name if CONFIG doesn't exist yet
  let sheetName;
  try {
    const config = getConfig();
    sheetName = config.SHEET_NAME;
  } catch (error) {
    Logger.log("CONFIG not available yet, using default sheet name");
    sheetName = DEFAULT_CONFIG.SHEET_NAME;
  }

  let sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
    Logger.log(`Created new sheet: ${sheetName}`);
  }

  return sheet;
}

/**
 * Create and setup CONFIG sheet
 */
function createConfigSheet() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let configSheet = spreadsheet.getSheetByName(
      DEFAULT_CONFIG.CONFIG_SHEET_NAME
    );

    if (!configSheet) {
      configSheet = spreadsheet.insertSheet(DEFAULT_CONFIG.CONFIG_SHEET_NAME);
      Logger.log("Created new CONFIG sheet");

      // Setup CONFIG sheet headers and default values immediately
      setupConfigHeaders(configSheet);

      // Move CONFIG sheet to the end (after main tracker sheet) - FIXED METHOD
      try {
        const sheets = spreadsheet.getSheets();
        if (sheets.length > 1) {
          spreadsheet.setActiveSheet(configSheet);
          spreadsheet.moveSheet(sheets.length);
        }
      } catch (moveError) {
        Logger.log(
          "Could not move CONFIG sheet (non-critical): " + moveError.toString()
        );
        // This is non-critical, continue without moving
      }
    } else {
      Logger.log("CONFIG sheet already exists");
      // Update existing CONFIG sheet
      setupConfigHeaders(configSheet);
    }

    return configSheet;
  } catch (error) {
    Logger.log("Error creating CONFIG sheet: " + error.toString());
    throw error;
  }
}

/**
 * Setup CONFIG sheet with headers and default values
 */
function setupConfigHeaders(configSheet) {
  try {
    Logger.log("Setting up CONFIG sheet headers...");

    // Clear existing content
    configSheet.clear();

    // Set up headers and explanations
    const configData = [
      ["⚙️ EMAIL TRACKER CONFIGURATION", "", "Current Value", "Description"],
      [
        "TIME_TRIGGER_HOURS",
        DEFAULT_CONFIG.TIME_TRIGGER_HOURS,
        "",
        "Hours between automatic email checks (e.g., 6, 12, 24)",
      ],
      [
        "MAX_RESULTS",
        DEFAULT_CONFIG.MAX_RESULTS,
        "",
        "Maximum emails to fetch per subject (e.g., 20, 50, 100)",
      ],
      [
        "DAYS_THRESHOLD",
        DEFAULT_CONFIG.DAYS_THRESHOLD,
        "",
        "Days after which follow-up is considered missing (e.g., 1, 2, 3)",
      ],
      ["", "", "", ""],
      ["📋 INSTRUCTIONS:", "", "", ""],
      ["• Edit values in column B to customize settings", "", "", ""],
      ["• Leave empty to use default values", "", "", ""],
      ["• Changes take effect on next email tracking run", "", "", ""],
      [
        '• Run "Setup Time Trigger" again after changing TIME_TRIGGER_HOURS',
        "",
        "",
        "",
      ],
      ["", "", "", ""],
      ["🎯 RECOMMENDED VALUES:", "", "", ""],
      [
        "• TIME_TRIGGER_HOURS: 6 (for active tracking) or 24 (daily)",
        "",
        "",
        "",
      ],
      ["• MAX_RESULTS: 50 (balance speed vs completeness)", "", "", ""],
      [
        "• DAYS_THRESHOLD: 2 (business day standard) or 1 (aggressive)",
        "",
        "",
        "",
      ],
    ];

    // Set all data at once
    const range = configSheet.getRange(1, 1, configData.length, 4);
    range.setValues(configData);

    // Format headers safely
    try {
      configSheet
        .getRange("A1:D1")
        .setBackground("#4285F4")
        .setFontColor("white")
        .setFontWeight("bold");
      configSheet
        .getRange("A6")
        .setBackground("#FF9800")
        .setFontColor("white")
        .setFontWeight("bold");
      configSheet
        .getRange("A12")
        .setBackground("#34A853")
        .setFontColor("white")
        .setFontWeight("bold");

      // Format configuration rows
      configSheet
        .getRange("A2:A4")
        .setBackground("#E3F2FD")
        .setFontWeight("bold");
      configSheet.getRange("B2:B4").setBackground("#FFFDE7"); // Highlight editable cells
    } catch (formatError) {
      Logger.log("Formatting error (non-critical): " + formatError.toString());
    }

    // Set column widths safely
    try {
      configSheet.setColumnWidth(1, 200); // Parameter names
      configSheet.setColumnWidth(2, 100); // Values (editable)
      configSheet.setColumnWidth(3, 100); // Current value
      configSheet.setColumnWidth(4, 400); // Description
    } catch (widthError) {
      Logger.log("Column width error (non-critical): " + widthError.toString());
    }

    // Add borders safely
    try {
      configSheet
        .getRange("A1:D4")
        .setBorder(true, true, true, true, true, true);
      configSheet
        .getRange("A6:D10")
        .setBorder(true, true, true, true, false, false);
      configSheet
        .getRange("A12:D15")
        .setBorder(true, true, true, true, false, false);
    } catch (borderError) {
      Logger.log("Border error (non-critical): " + borderError.toString());
    }

    // Update current values
    updateConfigCurrentValues(configSheet);

    Logger.log("CONFIG sheet setup completed successfully");
  } catch (error) {
    Logger.log("Error setting up CONFIG sheet headers: " + error.toString());
    throw error;
  }
}

/**
 * Update current values in CONFIG sheet
 */
function updateConfigCurrentValues(configSheet) {
  try {
    const config = getConfig();
    configSheet.getRange("C2").setValue(config.TIME_TRIGGER_HOURS);
    configSheet.getRange("C3").setValue(config.MAX_RESULTS);
    configSheet.getRange("C4").setValue(config.DAYS_THRESHOLD);

    // Add timestamp
    configSheet
      .getRange("C1")
      .setValue(`Last Updated: ${new Date().toLocaleString()}`);
  } catch (error) {
    Logger.log("Error updating current values: " + error.toString());
  }
}

/**
 * Setup headers in the sheet
 */
function setupHeaders(sheet) {
  try {
    const headers = [
      "Sr. No",
      "Email Subject (ADD SUBJECTS HERE)",
      "Thread ID",
      "Email Start Date",
      "Last Reply Date",
      "Last Followup By",
      "Follow-up Missing?",
      "Missing Days",
      "Email Status",
      "Priority",
      "Notes",
    ];

    // Set headers
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);

    // Format headers one by one to avoid issues
    for (let i = 1; i <= headers.length; i++) {
      const cell = sheet.getRange(1, i);
      cell.setBackground("#4285F4");
      cell.setFontColor("white");
      cell.setFontWeight("bold");
      cell.setHorizontalAlignment("center");
    }

    // Highlight the Email Subject column specially
    const subjectCell = sheet.getRange(1, COLUMNS.EMAIL_SUBJECT);
    subjectCell.setBackground("#FF9800");
    subjectCell.setFontColor("white");

    // Set column widths safely
    try {
      sheet.setColumnWidth(1, 60); // Sr. No
      sheet.setColumnWidth(2, 350); // Subject (wider for user input)
      sheet.setColumnWidth(3, 50); // Thread ID (small instead of hidden)
      sheet.setColumnWidth(4, 120); // Start Date
      sheet.setColumnWidth(5, 120); // Last Reply
      sheet.setColumnWidth(6, 150); // Last Followup By
      sheet.setColumnWidth(7, 120); // Missing?
      sheet.setColumnWidth(8, 100); // Missing Days
      sheet.setColumnWidth(9, 100); // Status
      sheet.setColumnWidth(10, 80); // Priority
      sheet.setColumnWidth(11, 200); // Notes
    } catch (widthError) {
      Logger.log("Column width setting error: " + widthError.toString());
    }

    // Freeze header row
    sheet.setFrozenRows(1);

    // Add instructions in a separate area safely
    try {
      sheet.getRange("M1").setValue("📧 EMAIL TRACKER INSTRUCTIONS:");
      sheet
        .getRange("M1")
        .setBackground("#FF5722")
        .setFontColor("white")
        .setFontWeight("bold");
      sheet.getRange("M2").setValue("1. Add email subjects in column B");
      sheet
        .getRange("M3")
        .setValue('2. Use "Email Tracker" menu → "Track My Emails"');
      sheet
        .getRange("M4")
        .setValue('3. Set up auto-tracking: Menu → "Setup Time Trigger"');
      sheet
        .getRange("M5")
        .setValue('4. Check "Email Tracker" menu for more options');
      sheet.getRange("M6").setValue("5. Red rows = missing follow-ups!");
    } catch (instructionError) {
      Logger.log("Instruction setting error: " + instructionError.toString());
    }
  } catch (error) {
    Logger.log("Error in setupHeaders: " + error.toString());
    throw error;
  }
}

/**
 * Add sample subjects to help user understand
 */
function addSampleSubjects(sheet) {
  try {
    const sampleSubjects = [
      "Project Alpha Status",
      "Client Meeting Follow-up",
      "Bug Report Discussion",
    ];

    // Add sample data with instructions
    for (let i = 0; i < sampleSubjects.length; i++) {
      const rowIndex = i + 2;

      try {
        sheet.getRange(rowIndex, COLUMNS.SR_NO).setValue(i + 1);
        sheet
          .getRange(rowIndex, COLUMNS.EMAIL_SUBJECT)
          .setValue(sampleSubjects[i]);
        sheet
          .getRange(rowIndex, COLUMNS.NOTES)
          .setValue("Sample - Replace with your email subjects");

        // Light background for sample rows
        const rowRange = sheet.getRange(rowIndex, 1, 1, COLUMNS.NOTES);
        rowRange.setBackground("#F3F3F3");
      } catch (rowError) {
        Logger.log(
          `Error setting sample row ${rowIndex}: ${rowError.toString()}`
        );
      }
    }

    // Add instruction row
    try {
      const instructionRow = sampleSubjects.length + 3;
      const instructionCell = sheet.getRange(
        instructionRow,
        COLUMNS.EMAIL_SUBJECT
      );
      instructionCell.setValue(
        "👆 Replace samples above with your actual email subjects to track"
      );
      instructionCell.setBackground("#FFFACD");
      instructionCell.setFontStyle("italic");
    } catch (instructionError) {
      Logger.log("Instruction row error: " + instructionError.toString());
    }
  } catch (error) {
    Logger.log("Error in addSampleSubjects: " + error.toString());
    // Don't throw error, just log it
  }
}

/**
 * Get subjects to track from the sheet
 */
function getSubjectsFromSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const subjectRange = sheet.getRange(2, COLUMNS.EMAIL_SUBJECT, lastRow - 1, 1);
  const subjects = subjectRange.getValues();

  const result = [];

  for (let i = 0; i < subjects.length; i++) {
    const subject = subjects[i][0];
    if (
      subject &&
      typeof subject === "string" &&
      subject.trim() !== "" &&
      !subject.includes("Replace") &&
      !subject.includes("👆")
    ) {
      result.push({
        subject: subject.trim(),
        rowIndex: i + 2, // +2 because we start from row 2 and i is 0-based
      });
    }
  }

  return result;
}

/**
 * Update row with email data
 */
function updateRowWithEmailData(
  sheet,
  rowIndex,
  thread,
  firstMessage,
  lastMessage,
  originalSubject,
  config
) {
  const startDate = firstMessage.getDate();
  const lastReplyDate = lastMessage.getDate();
  const threadId = thread.getId();
  const lastFollowupBy = getEmailSender(lastMessage);

  // Calculate missing days using config threshold
  const today = new Date();
  const daysDiff = Math.floor((today - lastReplyDate) / (1000 * 60 * 60 * 24));
  const isMissing = daysDiff > config.DAYS_THRESHOLD;

  // Determine status
  const status = thread.isUnread() ? "Unread" : "Read";

  // Auto-assign priority
  const priority = getPriorityFromSubject(originalSubject);

  // Get existing notes to preserve manual entries
  const existingNotes =
    sheet.getRange(rowIndex, COLUMNS.NOTES).getValue() || "";

  // Check if existing notes are manual (user-added) or auto-generated
  const isAutoNote =
    existingNotes.includes("📧") ||
    existingNotes.includes("Updated:") ||
    existingNotes.includes("Sample -") ||
    existingNotes.includes("Last updated:") ||
    existingNotes === "";

  // Create enhanced notes with more information
  let newNotes = "";

  if (!isAutoNote) {
    // Preserve manual notes and add system info on new lines
    const manualPart = existingNotes.split("\n")[0]; // Get first line only (manual notes)
    newNotes = manualPart + "\n";
  }

  // Add system information on new lines
  const messageCount = thread.getMessages().length;
  const isUnread = thread.isUnread();
  newNotes += `📧 ${messageCount} messages\n`;
  newNotes += `${isUnread ? "🔴 Unread" : "✅ Read"}\n`;
  newNotes += `🕒 Updated: ${new Date().toLocaleString()}`;

  // Update all columns for this row
  const rowData = [
    sheet.getRange(rowIndex, COLUMNS.SR_NO).getValue() || rowIndex - 1, // Keep existing Sr. No
    originalSubject, // Keep original subject from user
    threadId, // Thread ID
    startDate, // Email Start Date
    lastReplyDate, // Last Reply Date
    lastFollowupBy, // Last Followup By
    isMissing ? "YES" : "NO", // Follow-up Missing?
    daysDiff, // Missing Days
    status, // Email Status
    priority, // Priority
    newNotes, // Enhanced notes with preservation
  ];

  // Update the entire row
  sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]);

  // Apply conditional formatting
  const rowRange = sheet.getRange(rowIndex, 1, 1, COLUMNS.NOTES);
  if (isMissing) {
    rowRange.setBackground("#FFEBEE"); // Light red for missing follow-ups
  } else {
    rowRange.setBackground("white"); // Reset background
  }

  Logger.log(
    `Updated row ${rowIndex} for subject: ${originalSubject} (${daysDiff} days, threshold: ${config.DAYS_THRESHOLD})`
  );
}

/**
 * Update row when no emails found
 */
function updateRowWithNoEmails(sheet, rowIndex, subject) {
  // Get existing manual notes
  const existingNotes =
    sheet.getRange(rowIndex, COLUMNS.NOTES).getValue() || "";

  // Check if existing notes are manual or auto-generated
  const isAutoNote =
    existingNotes.includes("❌") ||
    existingNotes.includes("No emails found") ||
    existingNotes.includes("Sample -") ||
    existingNotes.includes("Last updated:") ||
    existingNotes === "";

  let newNotes = "";
  if (!isAutoNote) {
    // Preserve manual notes and add system info on new lines
    const manualPart = existingNotes.split("\n")[0]; // Get first line only (manual notes)
    newNotes = manualPart + "\n";
  }

  // Add system information on new lines
  newNotes += `❌ No emails found: ${subject}\n`;
  newNotes += `💡 Check spelling or try partial match\n`;
  newNotes += `🕒 Checked: ${new Date().toLocaleString()}`;

  sheet.getRange(rowIndex, COLUMNS.START_DATE).setValue("No emails found");
  sheet.getRange(rowIndex, COLUMNS.LAST_REPLY_DATE).setValue("");
  sheet.getRange(rowIndex, COLUMNS.LAST_FOLLOWUP_BY).setValue("");
  sheet.getRange(rowIndex, COLUMNS.FOLLOWUP_MISSING).setValue("N/A");
  sheet.getRange(rowIndex, COLUMNS.MISSING_DAYS).setValue("");
  sheet.getRange(rowIndex, COLUMNS.EMAIL_STATUS).setValue("Not Found");
  sheet.getRange(rowIndex, COLUMNS.PRIORITY).setValue("");
  sheet.getRange(rowIndex, COLUMNS.NOTES).setValue(newNotes);

  // Light yellow background for not found
  sheet.getRange(rowIndex, 1, 1, COLUMNS.NOTES).setBackground("#FFF9C4");
}

/**
 * Extract sender information from email
 */
function getEmailSender(message) {
  try {
    const from = message.getFrom();
    // Extract name from "Name <email@domain.com>" format
    const nameMatch = from.match(/^([^<]+)/);
    return nameMatch ? nameMatch[1].trim() : from;
  } catch (error) {
    return "Unknown";
  }
}

/**
 * Determine priority based on subject keywords
 */
function getPriorityFromSubject(subject) {
  const urgentKeywords = [
    "urgent",
    "asap",
    "immediate",
    "critical",
    "emergency",
  ];
  const highKeywords = ["important", "priority", "deadline", "meeting"];

  const lowerSubject = subject.toLowerCase();

  if (urgentKeywords.some((keyword) => lowerSubject.includes(keyword))) {
    return "Urgent";
  } else if (highKeywords.some((keyword) => lowerSubject.includes(keyword))) {
    return "High";
  } else {
    return "Normal";
  }
}

/**
 * Apply borders to all data rows - NEW FEATURE
 */
function applyBordersToDataRows(sheet) {
  try {
    const lastRow = sheet.getLastRow();
    const lastCol = COLUMNS.NOTES; // Up to Notes column

    if (lastRow > 1) {
      // If there's data beyond header row
      // Apply borders to all data rows (starting from row 2)
      const dataRange = sheet.getRange(2, 1, lastRow - 1, lastCol);

      // Set borders for all cells with data
      dataRange.setBorder(
        true, // top
        true, // left
        true, // bottom
        true, // right
        true, // vertical (internal)
        true, // horizontal (internal)
        "#CCCCCC", // color
        SpreadsheetApp.BorderStyle.SOLID
      );

      // Make header borders thicker
      const headerRange = sheet.getRange(1, 1, 1, lastCol);
      headerRange.setBorder(
        true, // top
        true, // left
        true, // bottom
        true, // right
        false, // vertical
        false, // horizontal
        "#000000", // black color for header
        SpreadsheetApp.BorderStyle.SOLID_THICK
      );

      Logger.log(`Applied borders to ${lastRow - 1} data rows`);
    }
  } catch (error) {
    Logger.log("Error applying borders (non-critical): " + error.toString());
  }
}

/**
 * Update last tracking time in the sheet
 */
function updateLastTrackingTime(sheet) {
  try {
    sheet.getRange("N6").setValue("Last Tracked:");
    sheet.getRange("N6").setFontWeight("bold");
    sheet.getRange("O6").setValue(new Date());
    sheet.getRange("O6").setNumberFormat("MM/dd/yyyy HH:mm:ss");
  } catch (error) {
    Logger.log("Error updating last tracking time: " + error.toString());
  }
}

/**
 * Get existing data from sheet
 */
function getExistingData(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  return sheet.getRange(2, 1, lastRow - 1, COLUMNS.NOTES).getValues();
}

// ================================
// MENU SYSTEM
// ================================

/**
 * Add custom menu to Google Sheets menubar
 */
function addCustomMenu() {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu("📧 Email Tracker")
      .addItem("🔄 Track My Emails", "trackEmails")
      .addSeparator()
      .addItem("⚙️ Setup Time Trigger (6h)", "setupTimeTrigger")
      .addItem("🗑️ Remove All Triggers", "removeAllTriggers")
      .addSeparator()
      .addItem("📊 Generate Summary Report", "generateSummaryReport")
      .addItem("🔍 Test Subject Detection", "testSubjectDetection")
      .addSeparator()
      .addItem("🔧 Open CONFIG Sheet", "openConfigSheet")
      .addItem("🔄 Refresh CONFIG Values", "refreshConfigValues")
      .addSeparator()
      .addItem("❓ Help & Instructions", "showHelp")
      .addToUi();

    Logger.log("Custom menu added successfully");
  } catch (error) {
    Logger.log("Error adding custom menu: " + error.toString());
  }
}

/**
 * Function called when spreadsheet opens - auto-adds menu
 */
function onOpen() {
  addCustomMenu();
}

/**
 * Open CONFIG sheet for easy access
 */
function openConfigSheet() {
  try {
    const config = getConfig();
    const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(
      config.CONFIG_SHEET_NAME
    );
    if (configSheet) {
      SpreadsheetApp.setActiveSheet(configSheet);
      SpreadsheetApp.getUi().alert(
        "CONFIG Sheet",
        "CONFIG sheet is now active. Edit values in column B to customize settings.\n\nChanges take effect on the next email tracking run.",
        SpreadsheetApp.getUi().Button.OK
      );
    } else {
      SpreadsheetApp.getUi().alert(
        "CONFIG Sheet Not Found",
        "CONFIG sheet not found. Please run setupSheet() first.",
        SpreadsheetApp.getUi().Button.OK
      );
    }
  } catch (error) {
    Logger.log("Error opening CONFIG sheet: " + error.toString());
  }
}

/**
 * Refresh CONFIG values and show current settings
 */
function refreshConfigValues() {
  try {
    const config = getConfig();
    const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(
      config.CONFIG_SHEET_NAME
    );

    if (configSheet) {
      updateConfigCurrentValues(configSheet);
    }

    const message = `Current Configuration:
    
⏰ TIME_TRIGGER_HOURS: ${config.TIME_TRIGGER_HOURS}
📊 MAX_RESULTS: ${config.MAX_RESULTS}  
📅 DAYS_THRESHOLD: ${config.DAYS_THRESHOLD}

To change these values:
1. Go to CONFIG sheet
2. Edit values in column B
3. Run "Track My Emails" or wait for next trigger`;

    SpreadsheetApp.getUi().alert(
      "Current Settings",
      message,
      SpreadsheetApp.getUi().Button.OK
    );
  } catch (error) {
    Logger.log("Error refreshing CONFIG values: " + error.toString());
    SpreadsheetApp.getUi().alert(
      "Error",
      "Error refreshing CONFIG: " + error.toString(),
      SpreadsheetApp.getUi().Button.OK
    );
  }
}

/**
 * Show help and instructions
 */
function showHelp() {
  try {
    const ui = SpreadsheetApp.getUi();

    // Split help into shorter, manageable sections
    const helpText = `📧 EMAIL TRACKER - HELP & INSTRUCTIONS

🚀 GETTING STARTED:
1. Add email subjects you want to track in column B
2. Use "Track My Emails" from the menu
3. Set up automatic tracking with "Setup Time Trigger"
4. Customize settings in CONFIG sheet

📝 HOW TO USE:
• Column B: Add the exact email subjects you want to track
• System searches Gmail for those subjects
• Data automatically populates in other columns

⚙️ MENU OPTIONS:
• Track My Emails: Manual email tracking
• Setup Time Trigger: Automatic tracking (uses CONFIG settings)
• Remove All Triggers: Stop automatic tracking
• Generate Summary Report: Get tracking statistics
• Test Subject Detection: See what subjects were found`;

    const helpText2 = `🔧 CONFIG SHEET:
• TIME_TRIGGER_HOURS: How often to check (6, 12, 24 hours)
• MAX_RESULTS: Max emails per subject (20, 50, 100)
• DAYS_THRESHOLD: When follow-up is "missing" (1, 2, 3 days)

🎯 TIPS:
• Use exact subject lines for best results
• Check spelling if "No emails found"
• Manual notes in Notes column are preserved
• Red rows = missing follow-ups (need attention)
• Empty CONFIG values = use defaults

❓ SUPPORT:
Check the execution logs for detailed error information.`;

    // Show help in two parts to avoid length issues
    const response = ui.alert(
      "📧 Email Tracker Help (Part 1)",
      helpText,
      ui.Button.OK_CANCEL
    );

    if (response === ui.Button.OK) {
      ui.alert("📧 Email Tracker Help (Part 2)", helpText2, ui.Button.OK);
    }
  } catch (error) {
    Logger.log("Error in showHelp: " + error.toString());

    // Fallback: simpler help message
    try {
      SpreadsheetApp.getUi().alert(
        "Email Tracker Help",
        "Email Tracker Help:\n\n" +
          "1. Add email subjects in column B\n" +
          "2. Use menu: Track My Emails\n" +
          "3. Customize settings in CONFIG sheet\n" +
          "4. Check execution logs for detailed info\n\n" +
          "For full documentation, check the script comments.",
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (fallbackError) {
      Logger.log("Fallback help also failed: " + fallbackError.toString());
    }
  }
}

// ================================
// TRIGGER MANAGEMENT
// ================================

/**
 * Set up time-based trigger (run this once)
 */
function setupTimeTrigger() {
  try {
    const config = getConfig();

    // Delete existing triggers
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach((trigger) => {
      if (trigger.getHandlerFunction() === "trackEmails") {
        ScriptApp.deleteTrigger(trigger);
      }
    });

    // Create new trigger with configured hours
    ScriptApp.newTrigger("trackEmails")
      .timeBased()
      .everyHours(config.TIME_TRIGGER_HOURS)
      .create();

    Logger.log(
      `Time-based trigger set up successfully - will run every ${config.TIME_TRIGGER_HOURS} hours`
    );

    try {
      SpreadsheetApp.getUi().alert(
        "Trigger Setup",
        `Automatic tracking trigger has been set up!\nEmails will be tracked every ${config.TIME_TRIGGER_HOURS} hours.\n\nTo change the frequency, edit TIME_TRIGGER_HOURS in the CONFIG sheet and run this again.`,
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (e) {
      // Ignore UI errors
    }
  } catch (error) {
    Logger.log("Error setting up trigger: " + error.toString());
    try {
      SpreadsheetApp.getUi().alert(
        "Trigger Error",
        "Error setting up trigger: " + error.toString(),
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (e) {
      // Ignore UI errors
    }
  }
}

/**
 * Remove all triggers
 */
function removeAllTriggers() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach((trigger) => ScriptApp.deleteTrigger(trigger));
    Logger.log("All triggers removed");

    try {
      SpreadsheetApp.getUi().alert(
        "Triggers Removed",
        "All automatic triggers have been removed.\nEmail tracking will only run when triggered manually.",
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (e) {
      // Ignore UI errors
    }
  } catch (error) {
    Logger.log("Error removing triggers: " + error.toString());
  }
}

// ================================
// ADVANCED FEATURES
// ================================

/**
 * Custom function to filter emails by specific subjects
 * Usage: Call this function with an array of subjects you want to track
 */
function trackSpecificSubjects(subjectsToTrack = []) {
  if (subjectsToTrack.length === 0) {
    // If no subjects provided, track all
    trackEmails();
    return;
  }

  try {
    const config = getConfig();
    const sheet = getOrCreateSheet();

    Logger.log(`Tracking specific subjects: ${subjectsToTrack.join(", ")}`);

    let totalProcessed = 0;
    let totalUpdated = 0;

    // Process each specific subject
    subjectsToTrack.forEach((subject, index) => {
      const subjectData = {
        subject: subject.trim(),
        rowIndex: index + 2, // Start from row 2
      };

      const result = processEmailSubject(sheet, subjectData, config);
      totalProcessed += result.processed;
      totalUpdated += result.updated;
    });

    updateLastTrackingTime(sheet);

    const message = `Specific subject tracking completed!\nProcessed: ${totalProcessed} emails\nUpdated: ${totalUpdated} entries`;
    Logger.log(message);

    try {
      SpreadsheetApp.getUi().alert(
        "Tracking Complete",
        message,
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (e) {
      // Ignore UI errors when run by trigger
    }
  } catch (error) {
    Logger.log("Error in trackSpecificSubjects: " + error.toString());
  }
}

/**
 * Generate summary report - ENHANCED FEATURE
 */
function generateSummaryReport() {
  try {
    const sheet = getOrCreateSheet();
    const data = getExistingData(sheet);
    const config = getConfig();

    // Calculate statistics
    let totalEmails = data.length;
    let missingFollowups = data.filter(
      (row) => row[COLUMNS.FOLLOWUP_MISSING - 1] === "YES"
    ).length;
    let urgentEmails = data.filter(
      (row) => row[COLUMNS.PRIORITY - 1] === "Urgent"
    ).length;
    let highPriorityEmails = data.filter(
      (row) => row[COLUMNS.PRIORITY - 1] === "High"
    ).length;
    let unreadEmails = data.filter(
      (row) => row[COLUMNS.EMAIL_STATUS - 1] === "Unread"
    ).length;
    let foundEmails = data.filter(
      (row) => row[COLUMNS.EMAIL_STATUS - 1] !== "Not Found"
    ).length;

    // Create or update report sheet - NEW FEATURE
    const reportSheet = createOrUpdateReportSheet(config, {
      totalEmails,
      missingFollowups,
      urgentEmails,
      highPriorityEmails,
      unreadEmails,
      foundEmails,
      data,
    });

    const summary = `📊 EMAIL TRACKING SUMMARY REPORT
Generated: ${new Date().toLocaleString()}

📈 OVERVIEW:
• Total Tracked Emails: ${totalEmails}
• Found Emails: ${foundEmails}
• Missing Follow-ups: ${missingFollowups} (${
      totalEmails > 0 ? Math.round((missingFollowups / totalEmails) * 100) : 0
    }%)
• Success Rate: ${
      totalEmails > 0
        ? Math.round(((totalEmails - missingFollowups) / totalEmails) * 100)
        : 0
    }%

🚨 PRIORITY BREAKDOWN:
• Urgent Emails: ${urgentEmails}
• High Priority: ${highPriorityEmails}
• Normal Priority: ${totalEmails - urgentEmails - highPriorityEmails}

📧 STATUS:
• Unread Messages: ${unreadEmails}
• Read Messages: ${totalEmails - unreadEmails}

⚙️ CURRENT CONFIG:
• Tracking Frequency: Every ${config.TIME_TRIGGER_HOURS} hours
• Max Results per Subject: ${config.MAX_RESULTS}
• Follow-up Threshold: ${config.DAYS_THRESHOLD} days

🎯 RECOMMENDATIONS:
${
  missingFollowups > 0
    ? `• URGENT: ${missingFollowups} emails need follow-up!`
    : "• ✅ All emails are up to date!"
}
${
  urgentEmails > 0
    ? `• HIGH: ${urgentEmails} urgent emails require attention`
    : ""
}
${unreadEmails > 0 ? `• INFO: ${unreadEmails} unread messages pending` : ""}

📋 REPORT SHEET:
• Detailed report saved to "${config.REPORT_SHEET_NAME}" sheet
• Historical data and trends available`;

    Logger.log(summary);

    // Fixed UI alert call
    try {
      SpreadsheetApp.getUi().alert(
        "📊 Email Tracking Summary",
        summary,
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (uiError) {
      Logger.log("UI alert error (non-critical): " + uiError.toString());
    }
  } catch (error) {
    Logger.log("Error generating summary report: " + error.toString());
    try {
      SpreadsheetApp.getUi().alert(
        "Report Error",
        "Error generating report: " + error.toString(),
        SpreadsheetApp.getUi().Button.OK
      );
    } catch (uiError) {
      Logger.log("UI error showing error dialog: " + uiError.toString());
    }
  }
}

/**
 * Create or update report sheet - NEW FEATURE
 */
function createOrUpdateReportSheet(config, stats) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let reportSheet = spreadsheet.getSheetByName(config.REPORT_SHEET_NAME);

    // Create sheet if it doesn't exist
    if (!reportSheet) {
      reportSheet = spreadsheet.insertSheet(config.REPORT_SHEET_NAME);
      Logger.log(`Created new report sheet: ${config.REPORT_SHEET_NAME}`);
      setupReportSheetHeaders(reportSheet);
    }

    // Add new report entry
    addReportEntry(reportSheet, config, stats);

    // Update charts and summary (if needed)
    updateReportSummary(reportSheet, stats);

    return reportSheet;
  } catch (error) {
    Logger.log("Error creating/updating report sheet: " + error.toString());
    throw error;
  }
}

/**
 * Setup headers for report sheet
 */
function setupReportSheetHeaders(reportSheet) {
  try {
    // Clear existing content
    reportSheet.clear();

    // Set up report headers
    const headers = [
      ["📊 YOUR EMAIL TRACKING REPORTS", "", "", "", "", "", ""],
      ["Generated on: " + new Date().toLocaleString(), "", "", "", "", "", ""],
      ["", "", "", "", "", "", ""],
      ["📅 HISTORICAL REPORTS:", "", "", "", "", "", ""],
      [
        "Date",
        "Time",
        "Total Emails",
        "Missing Follow-ups",
        "Urgent",
        "High Priority",
        "Unread",
      ],
      // Data rows will be added below
    ];

    // Set headers
    const headerRange = reportSheet.getRange(1, 1, headers.length, 7);
    headerRange.setValues(headers);

    // Format main header
    reportSheet
      .getRange("A1:G1")
      .merge()
      .setBackground("#4285F4")
      .setFontColor("white")
      .setFontWeight("bold")
      .setHorizontalAlignment("center")
      .setFontSize(14);

    // Format sub header
    reportSheet
      .getRange("A2:G2")
      .merge()
      .setBackground("#E3F2FD")
      .setFontStyle("italic")
      .setHorizontalAlignment("center");

    // Format section header
    reportSheet
      .getRange("A4:G4")
      .merge()
      .setBackground("#FF9800")
      .setFontColor("white")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");

    // Format column headers
    const colHeaderRange = reportSheet.getRange("A5:G5");
    colHeaderRange
      .setBackground("#34A853")
      .setFontColor("white")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");

    // Set column widths
    reportSheet.setColumnWidth(1, 100); // Date
    reportSheet.setColumnWidth(2, 100); // Time
    reportSheet.setColumnWidth(3, 120); // Total Emails
    reportSheet.setColumnWidth(4, 140); // Missing Follow-ups
    reportSheet.setColumnWidth(5, 80); // Urgent
    reportSheet.setColumnWidth(6, 120); // High Priority
    reportSheet.setColumnWidth(7, 100); // Unread

    // Freeze header rows
    reportSheet.setFrozenRows(5);

    Logger.log("Report sheet headers setup completed");
  } catch (error) {
    Logger.log("Error setting up report sheet headers: " + error.toString());
    throw error;
  }
}

/**
 * Add new report entry to historical data
 */
function addReportEntry(reportSheet, config, stats) {
  try {
    const now = new Date();
    const dateStr = Utilities.formatDate(
      now,
      Session.getScriptTimeZone(),
      "MM/dd/yyyy"
    );
    const timeStr = Utilities.formatDate(
      now,
      Session.getScriptTimeZone(),
      "HH:mm:ss"
    );

    // Find the next empty row after headers
    const lastRow = reportSheet.getLastRow();
    const newRow = lastRow + 1;

    // Prepare report data
    const reportData = [
      dateStr,
      timeStr,
      stats.totalEmails,
      stats.missingFollowups,
      stats.urgentEmails,
      stats.highPriorityEmails,
      stats.unreadEmails,
    ];

    // Add the new entry
    const dataRange = reportSheet.getRange(newRow, 1, 1, reportData.length);
    dataRange.setValues([reportData]);

    // Format the new row
    dataRange.setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      "#CCCCCC",
      SpreadsheetApp.BorderStyle.SOLID
    );

    // Alternate row colors for better readability
    if ((newRow - 5) % 2 === 0) {
      // Even rows (accounting for 5 header rows)
      dataRange.setBackground("#F8F9FA");
    }

    // Highlight rows with missing follow-ups
    if (stats.missingFollowups > 0) {
      reportSheet.getRange(newRow, 4).setBackground("#FFEBEE"); // Light red for missing follow-ups column
    }

    // Highlight urgent emails
    if (stats.urgentEmails > 0) {
      reportSheet.getRange(newRow, 5).setBackground("#FFEBEE"); // Light red for urgent column
    }

    Logger.log(`Added report entry for ${dateStr} ${timeStr}`);
  } catch (error) {
    Logger.log("Error adding report entry: " + error.toString());
  }
}

/**
 * Update report summary section - FIXED TO UPDATE NOT APPEND
 */
function updateReportSummary(reportSheet, stats) {
  try {
    // Fixed summary section positioning
    const summaryStartRow = 2;
    const summaryStartCol = 9; // Column I

    // Clear existing summary area first (to avoid appending)
    const clearRange = reportSheet.getRange(
      summaryStartRow,
      summaryStartCol,
      20,
      2
    );
    clearRange.clear();

    // Summary data
    const summaryData = [
      ["📈 CURRENT SUMMARY", ""],
      ["Total Tracked:", stats.totalEmails],
      ["Found Emails:", stats.foundEmails],
      ["Missing Follow-ups:", stats.missingFollowups],
      [
        "Success Rate:",
        `${
          stats.totalEmails > 0
            ? Math.round(
                ((stats.totalEmails - stats.missingFollowups) /
                  stats.totalEmails) *
                  100
              )
            : 0
        }%`,
      ],
      ["", ""],
      ["🚨 PRIORITIES", ""],
      ["Urgent:", stats.urgentEmails],
      ["High Priority:", stats.highPriorityEmails],
      [
        "Normal:",
        stats.totalEmails - stats.urgentEmails - stats.highPriorityEmails,
      ],
      ["", ""],
      ["📧 STATUS", ""],
      ["Unread:", stats.unreadEmails],
      ["Read:", stats.totalEmails - stats.unreadEmails],
      ["", ""],
      ["🕒 Last Updated:", new Date().toLocaleString()],
    ];

    // Set summary data
    const summaryRange = reportSheet.getRange(
      summaryStartRow,
      summaryStartCol,
      summaryData.length,
      2
    );
    summaryRange.setValues(summaryData);

    // Format summary headers (reapply formatting since we cleared)
    reportSheet
      .getRange(summaryStartRow, summaryStartCol, 1, 2)
      .merge()
      .setBackground("#4285F4")
      .setFontColor("white")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");
    reportSheet
      .getRange(summaryStartRow + 6, summaryStartCol, 1, 2)
      .merge()
      .setBackground("#FF9800")
      .setFontColor("white")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");
    reportSheet
      .getRange(summaryStartRow + 11, summaryStartCol, 1, 2)
      .merge()
      .setBackground("#34A853")
      .setFontColor("white")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");

    // Set column widths for summary
    reportSheet.setColumnWidth(summaryStartCol, 150);
    reportSheet.setColumnWidth(summaryStartCol + 1, 100);

    Logger.log("Updated report summary section (replaced, not appended)");
  } catch (error) {
    Logger.log(
      "Error updating report summary (non-critical): " + error.toString()
    );
  }
}

// ================================
// MANUAL TESTING FUNCTIONS
// ================================

/**
 * Test function to see what subjects are found
 */
function testSubjectDetection() {
  try {
    const sheet = getOrCreateSheet();
    const subjects = getSubjectsFromSheet(sheet);

    let message = "SUBJECT DETECTION TEST:\n\n";

    if (subjects.length === 0) {
      message +=
        "❌ No valid subjects found.\n\nPlease add subjects in column B of the Email Tracker sheet.";
    } else {
      message += `✅ Found ${subjects.length} subjects to track:\n\n`;
      subjects.forEach((s, index) => {
        message += `${index + 1}. Row ${s.rowIndex}: "${s.subject}"\n`;
      });
      message +=
        '\n💡 These subjects will be searched in Gmail when you run "Track My Emails".';
    }

    Logger.log("Found subjects to track:");
    subjects.forEach((s) => {
      Logger.log(`Row ${s.rowIndex}: "${s.subject}"`);
    });

    SpreadsheetApp.getUi().alert(
      "Subject Detection Test",
      message,
      SpreadsheetApp.getUi().Button.OK
    );
  } catch (error) {
    Logger.log("Error in testSubjectDetection: " + error.toString());
    SpreadsheetApp.getUi().alert(
      "Test Error",
      "Error in subject detection: " + error.toString(),
      SpreadsheetApp.getUi().Button.OK
    );
  }
}

/**
 * Test email search for a specific subject
 */
function testEmailSearch(testSubject = "") {
  if (!testSubject) {
    Logger.log(
      'Please provide a test subject. Example: testEmailSearch("Meeting Follow-up")'
    );
    SpreadsheetApp.getUi().alert(
      "Test Email Search",
      'To test email search for a specific subject, call this function from the script editor:\n\ntestEmailSearch("Your Subject Here")',
      SpreadsheetApp.getUi().Button.OK
    );
    return;
  }

  try {
    const config = getConfig();
    const searchQuery = `subject:"${testSubject}"`;
    Logger.log(`Testing search: ${searchQuery}`);

    const threads = GmailApp.search(
      searchQuery,
      0,
      Math.min(config.MAX_RESULTS, 5)
    );
    Logger.log(`Found ${threads.length} threads`);

    let message = `🔍 EMAIL SEARCH TEST\n\nSubject: "${testSubject}"\nQuery: ${searchQuery}\n\nResults: ${threads.length} threads found\n\n`;

    if (threads.length === 0) {
      message +=
        "❌ No emails found.\n\n💡 Try:\n• Checking spelling\n• Using partial subject\n• Verifying email exists in Gmail";
    } else {
      message += "✅ Found emails:\n\n";
      threads.slice(0, 3).forEach((thread, index) => {
        const messages = thread.getMessages();
        if (messages.length > 0) {
          message += `${index + 1}. "${messages[0].getSubject()}"\n   (${
            messages.length
          } messages)\n`;
        }
      });
      if (threads.length > 3) {
        message += `\n... and ${threads.length - 3} more`;
      }
    }

    Logger.log(message);
    SpreadsheetApp.getUi().alert(
      "Email Search Test Results",
      message,
      SpreadsheetApp.getUi().Button.OK
    );
  } catch (error) {
    Logger.log("Error in test search: " + error.toString());
    SpreadsheetApp.getUi().alert(
      "Search Test Error",
      "Error in email search test: " + error.toString(),
      SpreadsheetApp.getUi().Button.OK
    );
  }
}
