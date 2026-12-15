/**
 * ==========================================================
 * TEAM LEAD MENU
 * ==========================================================
 * Custom menu for the Team Lead Dashboard.
 */

/**
 * Creates the custom "Team Lead" menu on spreadsheet open.
 */
function onOpen() {

  SpreadsheetApp.getUi()

    .createMenu("👨‍💼 Team Lead")

    .addItem("🔄 Refresh Dashboard", "refreshDashboard")

    .addSeparator()

    .addItem("☕ Start Break", "startBreak")
    .addItem("✅ Return From Break", "returnFromBreak")

    .addSeparator()

    .addItem("📤 Generate Daily Report", "generateDailyReport")
    .addItem("📋 Export Queue Share", "exportQueueShare")

    .addSeparator()

    .addItem("📅 Generate Today's Schedule", "generateTodayFromWeekly")
    .addItem("📆 Generate Tomorrow's Schedule", "generateTomorrowFromWeekly")
    .addItem("⚡ Peak Cover Mode: " + getPeakCoverMenuLabel(), "togglePeakCoverMode")
    .addItem("🗑 Clear Today's Schedule", "clearTodaySchedule")

    .addSeparator()

    .addItem("👥 Sync Roster → Weekly Schedule", "syncRosterToWeeklyMenu")
    .addItem("🧹 Remove Weekly Rows Not on Roster", "pruneWeeklyFromRosterMenu")

    .addSeparator()

    .addItem("📧 Email Today's Break Schedules", "sendTodayScheduleEmailsMenu")
    .addItem("🔁 Resend Today's Break Schedules", "sendTodayScheduleEmailsForceMenu")
    .addItem("📧 Preview Schedule Email to FCMB", "previewFcmbScheduleEmailMenu")
    .addItem("📤 Send Previewed Schedule Email", "sendPreviewedFcmbScheduleEmailMenu")
    .addItem("🔔 Send Break Reminders (next 15 min)", "sendBreakRemindersMenu")
    .addItem("🔁 Resend Break Reminders (next 15 min)", "sendBreakRemindersForceMenu")
    .addItem("⏰ Check Overdue Breaks Now", "checkOverdueBreakAlertsMenu")
    .addItem("💬 Add WhatsApp Links to Daily Schedule", "addWhatsAppLinksToDailySchedule")
    .addItem("✅ Check WhatsApp Auto-Send Setup", "checkWhatsAppSetupMenu")

    .addSeparator()

    .addItem("📆 Set Selected Agent's Whole Week…", "setSelectedAgentWeek")
    .addItem("📆 Set Selected Agent's Week from Roster", "setSelectedAgentWeekFromRoster")
    .addItem("🧹 Clear Selected Agent's Week", "clearSelectedAgentWeek")

    .addSeparator()

    .addSubMenu(
      SpreadsheetApp.getUi().createMenu("🔧 System")
        .addItem("🩺 Health Check", "systemHealthCheck")
        .addItem("🔐 Verify Permissions", "verifyPermissions")
        .addItem("🔧 Rebuild Dashboard", "refreshDashboard")
        .addItem("⚡ Reinstall Triggers", "reinstallTriggers")
        .addItem("🔔 Install Notification Triggers", "installNotificationTriggers")
        .addItem("📊 System Report", "showSystemReport")
        .addItem("🔽 Refresh Queue Dropdowns", "refreshQueueDropdownsMenu")
    )

    .addToUi();
}


/**
 * Label for the Peak Cover Mode menu item, showing the current
 * state. Wrapped in try/catch so a property read can never stop
 * the menu from building on open.
 */
function getPeakCoverMenuLabel() {
  try {
    return isPeakCoverModeOn() ? "ON — Turn OFF" : "OFF — Turn ON";
  } catch (e) {
    return "OFF — Turn ON";
  }
}

/**
 * Peak Cover Mode toggle (2026-12-10, Winner): for rare days when
 * the Lagos team is unavailable and Abuja covers the whole queue.
 * Flips the PEAK_COVER_MODE Script Property and tells the lead
 * what changed and what to do next. It changes what the NEXT
 * generation produces — already-generated schedules do not change
 * until regenerated (Team Lead → Generate Today's Schedule).
 * Note: the menu label itself updates the next time the
 * spreadsheet is opened; the alert below states the new mode.
 */
function togglePeakCoverMode() {
  var ui = SpreadsheetApp.getUi();
  var nowOn = !isPeakCoverModeOn();
  setPeakCoverMode(nowOn);
  if (nowOn) {
    ui.alert(
      "Peak Cover Mode: ON",
      "Peak Cover Mode is now ON.\n\n" +
      "From the next schedule you generate, no agent on Calls will take a break between 11:00 AM and 2:00 PM (the peak window). " +
      "Morning Call agents take one 30-minute break each, one at a time, between 2:00 and 4:30 PM. Agents on Clara (chats) and Email are not affected and keep their usual breaks.\n\n" +
      "To apply it, run Team Lead → Generate Today's Schedule (or Tomorrow's). " +
      "Already-generated schedules do not change until you regenerate.\n\n" +
      "To go back to normal breaks, run this again to turn Peak Cover Mode OFF, then regenerate. " +
      "The menu label updates the next time you open the spreadsheet.",
      ui.ButtonSet.OK
    );
  } else {
    ui.alert(
      "Peak Cover Mode: OFF",
      "Peak Cover Mode is now OFF.\n\n" +
      "Breaks are back to the normal pattern (Morning Call 11:00 AM–1:30 PM first breaks, 1:30–4:00 PM second breaks).\n\n" +
      "To apply it, run Team Lead → Generate Today's Schedule (or Tomorrow's). " +
      "Already-generated schedules do not change until you regenerate. " +
      "The menu label updates the next time you open the spreadsheet.",
      ui.ButtonSet.OK
    );
  }
}


/**
 * Exports the current Queue Share data to a new sheet or file.
 * Note: generateDailyReport() now lives in DailyReport.js
 * (real report from Daily Operations), not here.
 */
function exportQueueShare() {
  if (typeof exportQueueShareToSheet === "function") {
    exportQueueShareToSheet();
    return;
  }

  SpreadsheetApp.getUi().alert(
    "Export Queue Share",
    "Export function is not available. Check QueueShare.js.",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}


/**
 * Clears today's generated schedule from Daily Schedule
 * and Daily Operations. Does NOT touch Weekly Schedule,
 * Agent Roster, Settings, Dashboard layout, Named Ranges,
 * dropdowns, or validation.
 *
 * Batch operations for performance:
 *   - Single clearContent() on Daily Schedule data area
 *   - Single getValues() + targeted column clear + single
 *     setValues() on Daily Operations data area
 */
function clearTodaySchedule() {

  var ui = SpreadsheetApp.getUi();

  var response = ui.alert(
    "Clear Today's Schedule",
    "Are you sure you want to clear today's generated schedule?\n\n" +
    "This will erase today's generated Daily Schedule and " +
    "Daily Operations only.\n\n" +
    "Weekly Schedule and Agent Roster will NOT be affected.",
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) return;

  var ss = SpreadsheetApp.getActive();

  // =========================================================
  // 1. CLEAR DAILY SCHEDULE — batch clearContent
  // =========================================================
  var scheduleSheet = getSheetOrThrow(ss, SHEETS.DAILY_SCHEDULE);
  scheduleSheet.getRange("A2:J500").clearContent();

  // =========================================================
  // 2. CLEAR DAILY OPERATIONS — batch read + targeted clear
  // =========================================================
  var ops = getSheetOrThrow(ss, SHEETS.DAILY_OPS);

  var dataRange = ops.getRange(
    OPS_DATA_START_ROW,
    1,
    MAX_OPS_ROWS,
    OPS_COL_COUNT
  );

  var data = dataRange.getValues();

  // Columns to clear (0-based indexes):
  //   5  = Queue           (F)
  //   6  = Break Slot      (G)
  //   7  = Scheduled Out   (H)
  //   8  = Scheduled Back  (I)
  //   9  = Login           (J)
  //   10 = Actual Out      (K)
  //   11 = Actual Back     (L)
  //   12 = Break Used      (M)
  //   13 = Variance        (N)
  //   14 = Status          (O)
  //   15 = Remarks         (P)
  //   16 = Override        (Q)
  //   17 = Override Time   (R)
  var colsToClear = [5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17];

  for (var i = 0; i < data.length; i++) {
    for (var j = 0; j < colsToClear.length; j++) {
      data[i][colsToClear[j]] = "";
    }
  }

  dataRange.setValues(data);

  SpreadsheetApp.flush();

  // =========================================================
  // 3. REFRESH DASHBOARD
  // =========================================================
  refreshDashboard();

  ui.alert(
    "Schedule Cleared",
    "Today's Daily Schedule and Daily Operations have been " +
    "cleared successfully.\n\n" +
    "Weekly Schedule and Agent Roster remain untouched.",
    ui.ButtonSet.OK
  );
}

/**
 * Re-applies the Agent Roster dropdowns from the current
 * queue list (2026-12-15): run this after queues are added
 * or renamed in code so the Queue dropdown in the sheet
 * offers the new names. Existing roster values are not
 * changed.
 */
function refreshQueueDropdownsMenu() {
  applyRosterValidation();
  SpreadsheetApp.getUi().alert(
    "Queue Dropdowns Refreshed",
    "The Agent Roster Queue dropdown now offers:\n\n" +
    ["Auto"].concat(QUEUES).join("\n") +
    "\n\nExisting roster values were not changed.",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}
