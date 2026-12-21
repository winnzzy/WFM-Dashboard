/**
 * ==========================================================
 * WEEKLY SCHEDULE GENERATOR
 * ==========================================================
 * Generates a daily schedule from the Weekly Schedule sheet
 * instead of reading directly from the Agent Roster.
 *
 * Flow:
 *   1. Read today's (or tomorrow's) shift column from Weekly Schedule
 *   2. Filter out OFF / Leave / blank agents
 *   3. Look up each agent in Agent Roster for supervisor, centre, queue
 *   4. Run the existing Scheduler break-slot and queue logic
 *   5. Write to Daily Schedule and Daily Operations
 *   6. Run updateAgentStatuses() and refreshDashboard()
 */

/**
 * Generates today's schedule from the Weekly Schedule sheet.
 * Called from menu: "Generate Today's Schedule".
 */
function generateTodayFromWeekly() {
  generateFromWeeklySchedule(0);
}

/**
 * Generates tomorrow's schedule from the Weekly Schedule sheet.
 * Called from menu: "Generate Tomorrow's Schedule".
 */
function generateTomorrowFromWeekly() {
  generateFromWeeklySchedule(1);
}

/**
 * Syncs Agent Roster shift values from the Weekly Schedule for the target day.
 * Leave is mirrored as OFF in the roster shift column because the roster shift
 * validation only supports Morning, Afternoon, Night, and OFF.
 *
 * @param {number} dayOffset
 * @returns {{targetDayName: string, updatedCount: number}}
 */
function syncRosterFromWeekly(dayOffset) {

  var ss = SpreadsheetApp.getActive();

  var ws = getSheetOrThrow(ss, SHEETS.WEEKLY_SCHEDULE);
  var roster = getSheetOrThrow(ss, SHEETS.AGENT_ROSTER);

  var targetDate = new Date();
  targetDate.setDate(targetDate.getDate() + dayOffset);

  var dayNames = [
    "Sunday", "Monday", "Tuesday",
    "Wednesday", "Thursday", "Friday", "Saturday"
  ];

  var colMap = {
    "Monday": 2,
    "Tuesday": 3,
    "Wednesday": 4,
    "Thursday": 5,
    "Friday": 6,
    "Saturday": 7,
    "Sunday": 8
  };

  var targetDayName = dayNames[targetDate.getDay()];
  var targetCol = colMap[targetDayName];

  if (!targetCol) {
    throw new Error("Could not determine weekday column for: " + targetDayName);
  }

  var wsData = ws.getRange(
    WEEKLY_DATA_START_ROW,
    1,
    MAX_WEEKLY_ROWS,
    8
  ).getValues();

  var weeklyShiftMap = {};

  for (var i = 0; i < wsData.length; i++) {
    var agentName = String(wsData[i][0]).trim();
    if (!agentName) continue;

    var weeklyShift = String(wsData[i][targetCol - 1]).trim();
    if (!weeklyShift) continue;

    weeklyShiftMap[agentName] = weeklyShift === "Leave" ? "OFF" : weeklyShift;
  }

  var rosterRange = roster.getRange(
    ROSTER_DATA_START_ROW,
    1,
    MAX_ROSTER_ROWS,
    10
  );
  var rosterData = rosterRange.getValues();
  var updatedCount = 0;

  for (var r = 0; r < rosterData.length; r++) {
    var rosterAgentName = String(rosterData[r][ROSTER_COL.NAME]).trim();
    if (!rosterAgentName) continue;

    if (!Object.prototype.hasOwnProperty.call(weeklyShiftMap, rosterAgentName)) {
      continue;
    }

    var syncedShift = weeklyShiftMap[rosterAgentName];

    if (rosterData[r][ROSTER_COL.SHIFT] !== syncedShift) {
      rosterData[r][ROSTER_COL.SHIFT] = syncedShift;
      updatedCount++;
    }
  }

  rosterRange.setValues(rosterData);

  return {
    targetDayName: targetDayName,
    updatedCount: updatedCount
  };
}


/**
 * Core function that reads the Weekly Schedule, resolves roster data,
 * and runs the Scheduler to produce Daily Schedule + Daily Operations.
 *
 * @param {number} dayOffset — 0 = today, 1 = tomorrow
 */
function generateFromWeeklySchedule(dayOffset) {

  var startTime = new Date().getTime();

  // Sheet-driven roster: agents added in Agent Roster appear in
  // Weekly Schedule first (blank day cells, for the lead to fill),
  // so "add an agent" never needs a code change.
  if (typeof ensureWeeklyHasRosterAgents === "function") {
    ensureWeeklyHasRosterAgents();
  }

  // Roster check BEFORE any schedule is written: surface duplicates,
  // missing shifts/queues and bad emails now, not at send time.
  // A warning here does not block generation unless the lead cancels.
  var rosterProblems = [];
  if (typeof validateRoster === "function") {
    rosterProblems = validateRoster();
  }
  if (rosterProblems.length > 0) {
    try {
      var _resp = SpreadsheetApp.getUi().alert(
        "Roster Issues Found",
        "Fix these in Agent Roster when you can — generation will continue:\n\n\u2022 " + rosterProblems.join("\n\u2022 ") + "\n\nGenerate anyway?",
        SpreadsheetApp.getUi().ButtonSet.YES_NO
      );
      if (_resp !== SpreadsheetApp.getUi().Button.YES) return;
    } catch (e) {}
  }

  syncRosterFromWeekly(dayOffset);

  var ss = SpreadsheetApp.getActive();

  var ws = getSheetOrThrow(ss, SHEETS.WEEKLY_SCHEDULE);
  var roster = getSheetOrThrow(ss, SHEETS.AGENT_ROSTER);
  var scheduleSheet = getSheetOrThrow(ss, SHEETS.DAILY_SCHEDULE);
  var ops = getSheetOrThrow(ss, SHEETS.DAILY_OPS);

  // =========================================================
  // STEP 1 — Determine target weekday column
  // =========================================================
  var targetDate = new Date();
  targetDate.setDate(targetDate.getDate() + dayOffset);

  var dayIndex = targetDate.getDay();

  // JavaScript: 0=Sun, 1=Mon ... 6=Sat
  // Weekly Schedule columns: A=Agent, B=Mon(2), C=Tue(3), D=Wed(4),
  //                          E=Thu(5), F=Fri(6), G=Sat(7), H=Sun(8)
  var dayNames = [
    "Sunday", "Monday", "Tuesday",
    "Wednesday", "Thursday", "Friday", "Saturday"
  ];
  var targetDayName = dayNames[dayIndex];

  // Column mapping: Monday=2, Tuesday=3 ... Sunday=8
  var colMap = {
    "Monday": 2,
    "Tuesday": 3,
    "Wednesday": 4,
    "Thursday": 5,
    "Friday": 6,
    "Saturday": 7,
    "Sunday": 8
  };

  var targetCol = colMap[targetDayName];

  if (!targetCol) {
    throw new Error("Could not determine weekday column for: " + targetDayName);
  }

  // =========================================================
  // STEP 2 — Read Weekly Schedule data
  // =========================================================
  var wsData = ws.getRange(
    WEEKLY_DATA_START_ROW,
    1,
    MAX_WEEKLY_ROWS,
    8
  ).getValues();

  // =========================================================
  // STEP 3 — Read Agent Roster into lookup map
  // =========================================================
  var rosterData = roster.getRange(
    ROSTER_DATA_START_ROW,
    1,
    MAX_ROSTER_ROWS,
    10
  ).getValues();

  var rosterMap = {};

  for (var r = 0; r < rosterData.length; r++) {

    var rName = String(rosterData[r][ROSTER_COL.NAME]).trim();
    if (!rName) continue;

    rosterMap[rName] = {
      name: rName,
      center: rosterData[r][ROSTER_COL.CENTER],
      supervisor: rosterData[r][ROSTER_COL.SUPERVISOR],
      queue: String(rosterData[r][ROSTER_COL.QUEUE]).trim(),
      status: String(rosterData[r][ROSTER_COL.AGENT_STATUS]).trim(),
      phone: String(rosterData[r][ROSTER_COL.PHONE] || "").trim(),
      email: String(rosterData[r][ROSTER_COL.EMAIL] || "").trim()
    };
  }

  // =========================================================
  // STEP 4 — Build active agent list from Weekly Schedule
  // =========================================================
  var activeAgents = [];
  var missingAgents = [];

  var scheduledCount = 0;
  var offCount = 0;
  var leaveCount = 0;

  for (var i = 0; i < wsData.length; i++) {

    var agentName = String(wsData[i][0]).trim();
    if (!agentName) continue;

    var shift = String(wsData[i][targetCol - 1]).trim(); // 0-based

    // Skip OFF, Leave, blank
    if (!shift || shift === "OFF") {
      offCount++;
      continue;
    }

    if (shift === "Leave") {
      leaveCount++;
      continue;
    }

    // Validate shift value
    if (!BREAK_SLOTS[shift]) {
      throw new Error(
        "Invalid shift value '" + shift + "' for agent " + agentName +
        " on " + targetDayName + ". Expected: Morning, Afternoon, Night, OFF, or Leave."
      );
    }

    // Look up roster data
    var rosterEntry = rosterMap[agentName];

    if (!rosterEntry) {
      missingAgents.push(agentName);
      continue;
    }

    // Skip inactive agents
    if (rosterEntry.status !== "Active") {
      continue;
    }

    scheduledCount++;

    activeAgents.push({
      name: agentName,
      center: rosterEntry.center,
      supervisor: rosterEntry.supervisor,
      shift: shift,
      preferredQueue: rosterEntry.queue
    });
  }

  // =========================================================
  // REMOVED AGENTS - skip with a warning, do not crash.
  // Agents in Weekly Schedule but NOT in Agent Roster were
  // removed (or never added) in the sheet, so they are skipped
  // here and named in the final alert. To keep them, add them
  // back to Agent Roster; to silence the warning, run Team Lead
  // -> Remove Weekly Rows Not on Roster.
  // =========================================================
  var skippedAgents = missingAgents.slice();

  // Assign Morning agents first, then Afternoon, then Night
  // (2026-12-15): in Peak Cover Mode the last Morning Call
  // break (P5, 4:00-4:30 PM) overlaps the first Afternoon
  // slot (A1, 4:00-5:00 PM), so Morning must claim its
  // breaks first and the Afternoon agent slides to A2.
  // Within a shift, fixed roster queues go before Auto so
  // flexible agents do not block fixed-queue assignments.
  // Roster order is otherwise preserved (stable sort).
  var shiftOrder = { "Morning": 0, "Afternoon": 1, "Night": 2 };
  activeAgents.sort(function(a, b) {
    var aShift = shiftOrder[a.shift];
    var bShift = shiftOrder[b.shift];
    if (aShift === undefined) aShift = 3;
    if (bShift === undefined) bShift = 3;
    if (aShift !== bShift) return aShift - bShift;

    var aIsAuto = String(a.preferredQueue || "").trim() === "Auto";
    var bIsAuto = String(b.preferredQueue || "").trim() === "Auto";

    if (aIsAuto === bIsAuto) return 0;
    return aIsAuto ? 1 : -1;
  });

  // Coverage caps scale with the day's headcount
  // (2026-12-21): no-two holds while a queue fits its
  // break slots; beyond that the limit rises just enough
  // that everyone gets their breaks and generation never
  // fails on capacity. Auto agents count toward every
  // queue on their shift, since they can land anywhere.
  var groupShiftCounts = {};
  var autoShiftCounts = {};
  activeAgents.forEach(function(agent) {
    if (String(agent.preferredQueue || "").trim() === "Auto") {
      autoShiftCounts[agent.shift] = (autoShiftCounts[agent.shift] || 0) + 1;
      return;
    }
    var id = coverageKey(agent.preferredQueue) + "|" + agent.shift;
    groupShiftCounts[id] = (groupShiftCounts[id] || 0) + 1;
  });
  var capOverrides = {};
  Object.keys(groupShiftCounts).forEach(function(id) {
    var parts = id.split("|");
    var headcount = groupShiftCounts[id] + (autoShiftCounts[parts[1]] || 0);
    // Keyed by group AND shift: a crowded Morning must
    // never loosen the Night limit (2026-12-21).
    capOverrides[id] = coverageCapFor(parts[0], parts[1], headcount);
  });
  // Night rests stagger across all queues (2026-12-21):
  // the Night limit comes from the total Night headcount,
  // so two Night agents always rest 12-3 AM and 3-6 AM
  // whatever queues they are on.
  var nightTotal = 0;
  activeAgents.forEach(function(agent) {
    if (agent.shift === "Night") nightTotal++;
  });
  Object.keys(capOverrides).forEach(function(id) {
    if (id.split("|")[1] === "Night") {
      capOverrides[id] = coverageCapFor(id.split("|")[0], "Night", nightTotal);
    }
  });
  setCoverageCapOverrides(capOverrides);

  // =========================================================
  // STEP 5 — Run Scheduler logic (same rules as generateDailySchedule)
  // =========================================================
  // Columns L–N now carry the second break (Morning Call
  // only, 2026-11-10), so clear them too on regeneration.
  scheduleSheet.getRange("A2:N500").clearContent();
  ops.getRange(
    OPS_DATA_START_ROW,
    1,
    MAX_OPS_ROWS,
    OPS_COL_COUNT
  ).clearContent();

  var scheduleRows = [];
  var operationRows = [];
  var scheduledBreaks = [];

  var scheduleDate = new Date(targetDate);
  scheduleDate.setHours(0, 0, 0, 0);

  // Track break slot usage per shift
  var slotAssignments = {};

  Object.keys(BREAK_SLOTS).forEach(function(shift) {
    slotAssignments[shift] = {};
    BREAK_SLOTS[shift].forEach(function(slot) {
      slotAssignments[shift][slot.slot] = [];
    });
  });

  // Shift counts for logging
  var morningCount = 0;
  var afternoonCount = 0;
  var nightCount = 0;

  activeAgents.forEach(function(agent) {

    var shift = agent.shift;

    // Count shifts
    if (shift === "Morning") morningCount++;
    else if (shift === "Afternoon") afternoonCount++;
    else if (shift === "Night") nightCount++;

    // =========================================================
    // BREAK SLOT ASSIGNMENT (same rules as Scheduler.js)
    // =========================================================
    var availableSlots = getBreakSlotsForShiftAndQueue(shift, agent.preferredQueue);
    var assignment = findBreakAssignment({
      agent: agent.name,
      shift: shift,
      preferredQueue: agent.preferredQueue,
      availableSlots: availableSlots,
      scheduleDate: scheduleDate,
      slotAssignments: slotAssignments,
      scheduledBreaks: scheduledBreaks
    });

    if (!assignment) {
      throw new Error(
        "No valid break slot and queue combination available for " + agent.name +
        " during the " + shift + " shift under the current coverage rules."
      );
    }

    var selectedSlot = assignment.slot;
    var selectedOut = assignment.scheduledOut;
    var selectedBack = assignment.scheduledBack;
    var queue = assignment.queue;

    if (!slotAssignments[shift][selectedSlot.slot]) {
      slotAssignments[shift][selectedSlot.slot] = [];
    }

    slotAssignments[shift][selectedSlot.slot].push({
      agent: agent.name,
      queue: queue
    });

    scheduledBreaks.push({
      agent: agent.name,
      queue: queue,
      shift: shift,
      slot: selectedSlot.slot,
      start: selectedOut,
      end: selectedBack
    });

    // =========================================================
    // SECOND BREAK — Morning Call only (2026-11-10).
    // Assigned right after the first break, from the
    // 1:30-3:00 PM second-break slots, in first-break
    // order. The same queue-coverage check runs, so a
    // second break can never overlap another Call break
    // (first or second) or an Afternoon Call break.
    // Daily Operations keeps one row per agent for the
    // first break; the second break lives on the Daily
    // Schedule row (columns L-N), so dashboard counts,
    // the daily report and break tracking are untouched.
    // =========================================================
    var secondBreak = null;
    var secondSlots = getSecondBreakSlotsForShiftAndQueue(shift, agent.preferredQueue);
    if (secondSlots.length > 0) {
      // Prefer the second-break slot starting about 2 hours
      // after the first break ends (2026-11-25). With doubled
      // slots, first-fitting order would hand the agent with
      // the latest first break the earliest second break -
      // e.g. a 12:30 PM first break followed by a 1:30 PM
      // second, 30 minutes later. Sorting by distance from
      // the 2-hour target keeps every agent's gap at ~2 hours.
      var targetSecondStart = new Date(selectedBack.getTime() + 2 * 60 * 60000);
      var orderedSecondSlots = secondSlots.slice().sort(function(a, b) {
        var aStart = buildDateTime(scheduleDate, a.start);
        var bStart = buildDateTime(scheduleDate, b.start);
        var aDiff = aStart ? Math.abs(aStart.getTime() - targetSecondStart.getTime()) : 1e15;
        var bDiff = bStart ? Math.abs(bStart.getTime() - targetSecondStart.getTime()) : 1e15;
        return aDiff - bDiff;
      });
      // A second break can never start before the first break ends.
      // In normal mode this changes nothing (second slots start
      // 1:30 PM, first breaks end by 1:00 PM). In Peak Cover Mode
      // the first and second slots share the 2:00-4:30 PM window,
      // so without this the 2-hour sort could hand an agent a
      // second break earlier than - or at the same time as -
      // their first break.
      orderedSecondSlots = orderedSecondSlots.filter(function(s) {
        var sStart = buildDateTime(scheduleDate, s.start);
        return sStart && sStart.getTime() >= selectedBack.getTime();
      });
      var secondAssignment = findBreakAssignment({
        agent: agent.name,
        shift: shift,
        preferredQueue: queue,
        availableSlots: orderedSecondSlots,
        scheduleDate: scheduleDate,
        slotAssignments: slotAssignments,
        scheduledBreaks: scheduledBreaks
      });
      if (!secondAssignment) {
        throw new Error(
          "No valid second break slot available for " + agent.name +
          " during the " + shift + " shift under the current coverage rules."
        );
      }
      secondBreak = {
        slot: secondAssignment.slot.slot,
        out: secondAssignment.scheduledOut,
        back: secondAssignment.scheduledBack
      };
      scheduledBreaks.push({
        agent: agent.name,
        queue: queue,
        shift: shift,
        slot: secondBreak.slot,
        start: secondBreak.out,
        end: secondBreak.back
      });
    }

    // =========================================================
    // BUILD SCHEDULE ROW
    // =========================================================
    var scheduledOut = selectedOut;
    var scheduledBack = selectedBack;

    if (!scheduledOut || !scheduledBack) {
      throw new Error(
        "Invalid break slot time for " + agent.name +
        " (" + selectedSlot.start + " - " + selectedSlot.end + ")"
      );
    }

    scheduleRows.push([
      scheduleRows.length + 1,
      agent.name,
      agent.center,
      agent.supervisor,
      shift,
      queue,
      selectedSlot.slot,
      scheduledOut,
      scheduledBack,
      "Scheduled",
      "", // K: WhatsApp link, filled in by addWhatsAppLinksToDailySchedule
      secondBreak ? secondBreak.slot : "",
      secondBreak ? secondBreak.out : "",
      secondBreak ? secondBreak.back : ""
    ]);

    // =========================================================
    // BUILD OPERATIONS ROW
    // =========================================================
    operationRows.push([
      new Date(scheduleDate),    // A: Date
      agent.name,                // B
      agent.center,              // C
      agent.supervisor,          // D
      shift,                     // E
      queue,                     // F
      selectedSlot.slot,         // G
      scheduledOut,              // H
      scheduledBack,             // I
      "",                        // J: Login
      "",                        // K: Actual Out
      "",                        // L: Actual Back
      "",                        // M: Break Used
      "",                        // N: Variance
      STATUS.ON_QUEUE,           // O: Status
      "",                        // P: Remarks
      "",                        // Q: Override
      ""                         // R: Override Time
    ]);
  });

  validateGeneratedBreakAssignments(scheduledBreaks);

  // =========================================================
  // STEP 6 & 7 — WRITE TO SHEETS (BATCH WRITE)
  // =========================================================
  if (scheduleRows.length > 0) {
    // Second-break headers (columns L-N), set on every
    // generation so they are there even on a sheet that
    // was built before second breaks existed.
    scheduleSheet.getRange(1, 12, 1, 3)
      .setValues([["2nd Break Slot", "2nd Out", "2nd Back"]])
      .setBackground(COLORS.HEADER_BG)
      .setFontColor(COLORS.HEADER_TEXT)
      .setFontWeight("bold")
      .setHorizontalAlignment("center");
    scheduleSheet.setColumnWidth(12, 110);
    scheduleSheet.setColumnWidth(13, 140);
    scheduleSheet.setColumnWidth(14, 140);

    scheduleSheet
      .getRange(2, 1, scheduleRows.length, 14)
      .setValues(scheduleRows);

    // Display guard: Scheduled Out (H) / Scheduled Back (I) on the
    // Daily Schedule sheet must always render as times, never as dates.
    // These cells can carry stale date number-formats from earlier edits,
    // which makes valid break times display as bare dates (e.g. 10/14/2026).
    // Display only - slot assignment rules are untouched.
    scheduleSheet
      .getRange(2, 8, scheduleRows.length, 2)
      .setNumberFormat("h:mm AM/PM");
    scheduleSheet
      .getRange(2, 13, scheduleRows.length, 2)
      .setNumberFormat("h:mm AM/PM");
  }

  if (operationRows.length > 0) {
    ops
      .getRange(OPS_DATA_START_ROW, 1, operationRows.length, OPS_COL_COUNT)
      .setValues(operationRows);
  }

  // One-tap WhatsApp links (column K) from Roster phone numbers.
  // Manual by design until a WhatsApp Business API is configured.
  if (typeof addWhatsAppLinksToDailySchedule === "function") {
    try { addWhatsAppLinksToDailySchedule(); } catch (e) {}
  }

  // Regeneration clears data rows, so reapply calculated formulas.
  applyFormulas();

  SpreadsheetApp.flush();

  // =========================================================
  // STEP 8 — Run Status Engine
  // =========================================================
  updateAgentStatuses();

  // =========================================================
  // STEP 9 — Refresh Dashboard
  // =========================================================
  refreshDashboard();

  // =========================================================
  // LOGGING
  // =========================================================
  var endTime = new Date().getTime();
  var durationMs = endTime - startTime;
  var durationSec = Math.round(durationMs / 1000);

  var logSheet = ss.getSheetByName(SHEETS.DASHBOARD);

  if (logSheet) {
    var logRow = 72; // Row below SYSTEM LOG header
    logSheet.getRange(logRow, 1, 1, 8).setValues([[
      targetDayName + (dayOffset === 0 ? " (Today)" : " (Tomorrow)"),
      targetDate.toLocaleDateString(),
      Session.getEffectiveUser().getEmail(),
      scheduledCount + " scheduled (" +
        morningCount + "M, " +
        afternoonCount + "A, " +
        nightCount + "N)",
      offCount + " OFF",
      leaveCount + " Leave",
      durationSec + "s",
      "Generated at " + new Date().toLocaleTimeString()
    ]]);
  }

  SpreadsheetApp.flush();

  SpreadsheetApp.getUi().alert(
    targetDayName + " Schedule Generated\n\n" +
    "Agents scheduled: " + scheduledCount + "\n" +
    "  Morning: " + morningCount + "\n" +
    "  Afternoon: " + afternoonCount + "\n" +
    "  Night: " + nightCount + "\n" +
    "OFF: " + offCount + "\n" +
    "Leave: " + leaveCount +
    (rosterProblems.length > 0
      ? "\n\nRoster issues (generation continued):\n\u2022 " + rosterProblems.join("\n\u2022 ")
      : "") +
    (skippedAgents.length > 0
      ? "\n\nSkipped (in Weekly, not on Roster):\n\u2022 " + skippedAgents.join("\n\u2022 ")
      : "") + "\n\n" +
    "Duration: " + durationSec + " seconds" +
    (isPeakCoverModeOn()
      ? "\n\nPeak Cover Mode is ON \u2014 no Call breaks 11:00 AM\u20132:00 PM."
      : "") +
    "\n\nNext: Team Lead -> Email Today's Break Schedules to notify agents."
  );
}