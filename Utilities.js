/**
 * ==========================================================
 * WFM DASHBOARD
 * Utilities.gs — Shared constants and helper functions
 * ==========================================================
 */

/**
 * Daily Operations column indexes (0-based for array access).
 * Maps to columns A–R in the "Daily Operations" sheet.
 */
const COL = {
  DATE: 0,              // A
  AGENT: 1,             // B
  TEAM: 2,              // C
  SUPERVISOR: 3,        // D
  SHIFT: 4,             // E
  QUEUE: 5,             // F
  BREAK_SLOT: 6,        // G
  SCHEDULED_OUT: 7,     // H
  SCHEDULED_BACK: 8,    // I
  LOGIN: 9,             // J
  ACTUAL_OUT: 10,       // K
  ACTUAL_BACK: 11,      // L
  BREAK_USED: 12,       // M
  VARIANCE: 13,         // N
  STATUS: 14,           // O
  REMARKS: 15,          // P
  OVERRIDE: 16,         // Q
  OVERRIDE_TIME: 17     // R
};

/**
 * Total number of columns in the Daily Operations sheet.
 */
const OPS_COL_COUNT = 18;

/**
 * Roster sheet column indexes (0-based for array access).
 * Maps to columns A–J in the "Agent Roster" sheet.
 * Phone (D) and Email (E) are now first-class: they drive
 * break/schedule notifications in Notifications.js. They were
 * previously present as columns but ignored by the code.
 */
const ROSTER_COL = {
  NAME: 0,          // A
  CENTER: 1,        // B
  SUPERVISOR: 2,    // C
  PHONE: 3,         // D — WhatsApp number
  EMAIL: 4,         // E — notification email
  SHIFT: 5,         // F
  AGENT_STATUS: 6,  // G (Active/Inactive)
  QUEUE: 7,         // H
  GROUP: 8,         // I
  REMARKS: 9        // J
};

/**
 * Queue names — single source of truth.
 */
const QUEUES = [
  "Call",
  "Email",
  "Clara",
  "Ebanqo",
  "Calls/Clara/Emails",
  "Calls/Clara",
  "Email/Calls",
  "Training"
];

/**
 * Morning Call agents get TWO 30-minute breaks, not one
 * (2026-11-10, Winner): every other queue gets a full
 * 60 minutes in one block, but Morning Call only got a
 * single 30-minute slot — the second 30 minutes was
 * never allotted. Afternoon Call already gets 60 minutes
 * in one block (A1 3:00–4:00 PM), so this is Morning
 * Call only.
 *
 * First breaks run late morning, back to back:
 *   M1 11:00–11:30 AM, M2 11:30 AM–12:00 PM,
 *   M3 12:00–12:30 PM, M4 12:30–1:00 PM.
 * (The old M3/M4 at 3:00/3:30 PM are retired as first
 * breaks: that window belongs to the Afternoon Call
 * breaks, and the queue-coverage rule — no two Call
 * breaks overlapping — would have rejected them anyway
 * whenever an Afternoon Call agent was on break 3–4 PM.
 * That is also why a third Morning Call agent used to
 * overflow to an invented M6 slot instead of M3.)
 *
 * Second breaks run 1:30–3:00 PM, in the same order as
 * the first breaks, so each agent's second break lands
 * about 2 hours after their first:
 *   S1 1:30–2:00 PM, S2 2:00–2:30 PM, S3 2:30–3:00 PM.
 *
 * Headcount cap removed 2026-11-25 (Winner: no restriction
 * on how many agents may be put on Calls or Clara). The old
 * zero-overlap coverage rule capped Morning Call at 3 agents:
 * a 4th agent's second break overflowed to 3:00 PM and hit
 * the Afternoon Call break, failing the whole generation.
 * Coverage now allows at most MAX_CONCURRENT_BREAKS_PER_QUEUE
 * agents on break at once on one queue (see below), and
 * assignment prefers a free slot first, doubling up only
 * when every slot is taken — so the 4th–7th Morning Call
 * agents share M1–M4 / S1–S3 two at a time, and the 7th
 * takes the extra S4 slot:
 *   S4 3:00–3:30 PM (shares the window with the Afternoon
 *   Call break that starts at 3:00 PM; at most two agents
 *   are on break then, and the rest of the Call queue is
 *   still working).
 */
const MORNING_CALL_BREAK_SLOTS = [
  { slot: "M1", start: "11:00 AM", end: "11:30 AM" },
  { slot: "M2", start: "11:30 AM", end: "12:00 PM" },
  { slot: "M3", start: "12:00 PM", end: "12:30 PM" },
  { slot: "M4", start: "12:30 PM", end: "1:00 PM" }
];

const MORNING_CALL_SECOND_BREAK_SLOTS = [
  { slot: "S1", start: "1:30 PM", end: "2:00 PM" },
  { slot: "S2", start: "2:00 PM", end: "2:30 PM" },
  { slot: "S3", start: "2:30 PM", end: "3:00 PM" },
  { slot: "S4", start: "3:00 PM", end: "3:30 PM" }
];

/**
 * PEAK COVER MODE (2026-12-10, Winner): a rare, special-occasion
 * toggle for days when the Lagos team is unavailable and the Abuja
 * team covers the whole queue. While it is ON, nobody on Calls
 * takes a break during the peak window, 11:00 AM-2:00 PM, so the
 * phones stay covered. Agents on Clara (chats) and Email are not
 * affected — their breaks still run inside the peak window.
 *
 * How it works, Morning Call only (Afternoon Call breaks are
 * already 3:00 PM or later, Night never touches 11 AM-2 PM):
 *   - First breaks move to the afternoon: P1 2:00-2:30 PM,
 *     P2 2:30-3:00 PM, P3 3:00-3:30 PM. The list is short on
 *     purpose: with 5 Call agents the first breaks pack into
 *     P1-P3 (doubled two at a time) so the latest first break
 *     ends by 3:30 PM and every agent still has room for a
 *     second 30 minutes before the 5:00 PM close. A longer
 *     list would hand the last agent a 4:00-4:30 PM first
 *     break, after which no second break can fit (it would
 *     have to end at 5:00 PM, which the strict close rule
 *     forbids) and generation would fail for that agent.
 *   - Second breaks use P1-P5 (2:00-4:30 PM), same ~2-hour
 *     target sort as normal, and are filtered to start at or
 *     after the first break ends (see the generator).
 *   - Capacity: peak mode fits up to 5 Morning Call agents
 *     (the most on any day of the 7-13 Dec week is 5, Friday).
 *     A 6th agent would fail loudly naming the agent — switch
 *     the toggle back off if that ever happens.
 * The mode is a Script Property (PEAK_COVER_MODE = "ON"/"OFF",
 * default OFF) flipped from Team Lead -> Peak Cover Mode. It
 * changes what the NEXT generation produces; already-generated
 * schedules do not change until regenerated. Turning it OFF
 * restores the exact normal pattern — nothing else is touched.
 */
const PEAK_COVER_PROPERTY_KEY = "PEAK_COVER_MODE";

/**
 * Peak window: no Call break may overlap 11:00 AM-2:00 PM.
 * A break starting exactly at 2:00 PM is outside the window;
 * a break ending exactly at 2:00 PM (1:30-2:00) is inside it.
 */
const PEAK_WINDOW = { start: "11:00 AM", end: "2:00 PM" };

const PEAK_MORNING_CALL_BREAK_SLOTS = [
  { slot: "P1", start: "2:00 PM", end: "2:30 PM" },
  { slot: "P2", start: "2:30 PM", end: "3:00 PM" },
  { slot: "P3", start: "3:00 PM", end: "3:30 PM" }
];

const PEAK_MORNING_CALL_SECOND_BREAK_SLOTS = [
  { slot: "P1", start: "2:00 PM", end: "2:30 PM" },
  { slot: "P2", start: "2:30 PM", end: "3:00 PM" },
  { slot: "P3", start: "3:00 PM", end: "3:30 PM" },
  { slot: "P4", start: "3:30 PM", end: "4:00 PM" },
  { slot: "P5", start: "4:00 PM", end: "4:30 PM" }
];

/**
 * True when Peak Cover Mode is switched on (Script Property
 * PEAK_COVER_MODE = "ON"). Absent or anything else means OFF.
 * Safe to call from onOpen and from the simulator: a missing
 * PropertiesService just means OFF.
 */
function isPeakCoverModeOn() {
  try {
    return PropertiesService.getScriptProperties()
      .getProperty(PEAK_COVER_PROPERTY_KEY) === "ON";
  } catch (e) {
    return false;
  }
}

/**
 * Switches Peak Cover Mode on or off. Returns the new state.
 */
function setPeakCoverMode(on) {
  PropertiesService.getScriptProperties()
    .setProperty(PEAK_COVER_PROPERTY_KEY, on ? "ON" : "OFF");
  return !!on;
}

/**
 * Maximum agents on break at the same time on one queue
 * (2026-11-25, Winner: no headcount cap per queue). The
 * Scheduler header always said "max 2 agents per slot";
 * the old coverage code enforced zero overlap instead,
 * which capped every queue at its fixed slot count. Two
 * is safe here because assignment doubles up only when
 * no free slot exists: a queue with 1–2 agents never
 * doubles (a free slot always exists), and a bigger queue
 * always keeps the rest of its agents on queue.
 */
const MAX_CONCURRENT_BREAKS_PER_QUEUE = 2;

/**
 * Shift hours (2026-11-30, Winner): Morning 8:00 AM-5:00 PM,
 * Afternoon 11:00 AM-8:00 PM, Night 8:00 PM-8:00 AM.
 * No break may start before the shift starts or end after it
 * closes. The old overflow appended back-to-back slots without
 * any limit, so with all 9 nesting agents on Morning Clara
 * (11 agents on one queue) the last two got breaks at 5-6 and
 * 6-7 PM - after the 5 PM close. That must never happen again.
 */
const SHIFT_HOURS = {
  Morning:   { start: "8:00 AM",  end: "5:00 PM" },
  Afternoon: { start: "11:00 AM", end: "8:00 PM" },
  Night:     { start: "8:00 PM",  end: "8:00 AM" }
};

/**
 * True when a break sits entirely inside its shift's hours.
 * The end is STRICT (2026-11-30, Winner): a break must end
 * BEFORE the shift closes, not at it - a 4:00-5:00 PM break
 * on a shift closing at 5:00 PM means the agent never comes
 * back to work. Night spans midnight, so its breaks run after
 * midnight on the schedule date and only the 8:00 AM close
 * binds.
 */
function isBreakWithinShiftHours(shift, date, start, end) {
  var bounds = SHIFT_HOURS[shift];
  if (!bounds) return true;
  if (shift === "Night") {
    var nightClose = buildDateTime(date, bounds.end);
    return !!nightClose && end.getTime() < nightClose.getTime();
  }
  var shiftStart = buildDateTime(date, bounds.start);
  var shiftEnd = buildDateTime(date, bounds.end);
  if (!shiftStart || !shiftEnd) return true;
  return start.getTime() >= shiftStart.getTime() &&
    end.getTime() < shiftEnd.getTime();
}

/**
 * Call-family queues: "Call" itself, and the combined
 * queues that work the Call queue ("Calls/Clara",
 * "Calls/Clara/Emails", "Email/Calls"). They all use the
 * Morning Call 30-minute pattern when on Morning shift.
 */
function isCallFamilyQueue(queue) {
  var queueKey = normalizeQueueName(queue);
  return queueKey === "call" ||
    queueKey === "calls/clara/emails" ||
    queueKey === "calls/clara" ||
    queueKey === "email/calls";
}

/**
 * Returns the break slots to use for a specific shift and queue.
 * Only Morning + Call uses the special 30-minute pattern.
 *
 * @param {string} shift
 * @param {string} queue
 * @returns {Array<Object>}
 */
function getBreakSlotsForShiftAndQueue(shift, queue) {
  if (shift === "Morning" && isCallFamilyQueue(queue)) {
    if (isPeakCoverModeOn()) {
      return PEAK_MORNING_CALL_BREAK_SLOTS;
    }
    return MORNING_CALL_BREAK_SLOTS;
  }

  return BREAK_SLOTS[shift] || [];
}

/**
 * Second-break slots for a shift and queue, or [] when
 * the agent gets no second break (everyone except
 * Morning Call — see the note above).
 */
function getSecondBreakSlotsForShiftAndQueue(shift, queue) {
  if (shift === "Morning" && isCallFamilyQueue(queue)) {
    if (isPeakCoverModeOn()) {
      return PEAK_MORNING_CALL_SECOND_BREAK_SLOTS;
    }
    return MORNING_CALL_SECOND_BREAK_SLOTS;
  }
  return [];
}

/**
 * Normalizes and validates the roster queue for scheduling.
 * @param {string} rosterQueue
 * @param {string} agent
 * @returns {string}
 */
function getAssignedQueueFromRoster(rosterQueue, agent) {
  var normalizedQueue = String(rosterQueue || "").trim();
  var allowedQueues = QUEUES.concat(["Auto"]);

  if (!normalizedQueue) {
    throw new Error(
      "Missing roster queue for " + agent +
      ". Set Queue Preference in Agent Roster before scheduling."
    );
  }

  if (allowedQueues.indexOf(normalizedQueue) === -1) {
    throw new Error(
      "Invalid roster queue '" + normalizedQueue + "' for " + agent +
      ". Allowed values: " + allowedQueues.join(", ") + "."
    );
  }

  return normalizedQueue;
}

/**
 * Returns queue candidates based on roster configuration.
 * Fixed queue values must stay on that queue.
 * "Auto" means try all queues in default order.
 *
 * @param {string} rosterQueue
 * @param {string} agent
 * @returns {Array<string>}
 */
function getQueueCandidates(rosterQueue, agent) {
  var assignedQueue = getAssignedQueueFromRoster(rosterQueue, agent);

  if (assignedQueue === "Auto") {
    return QUEUES.slice();
  }

  return [assignedQueue];
}

/**
 * Counts how many scheduled breaks already exist for a queue in a shift.
 * @param {Array<Object>} assignments
 * @param {string} shift
 * @param {string} queue
 * @returns {number}
 */
function getShiftQueueLoad(assignments, shift, queue) {
  var queueKey = normalizeQueueName(queue);

  return assignments.filter(function(assignment) {
    return assignment.shift === shift &&
      normalizeQueueName(assignment.queue) === queueKey;
  }).length;
}

/**
 * Selects the first valid slot for an agent.
 * Queue comes from roster (or all queues if roster value is "Auto").
 * @param {Object} options
 * @returns {{slot: Object, scheduledOut: Date, scheduledBack: Date, queue: string}|null}
 */
function findBreakAssignment(options) {
  var queueCandidates = getQueueCandidates(
    options.preferredQueue,
    options.agent
  );

  var orderedQueueCandidates = queueCandidates;

  // Auto can use any queue; prefer least-loaded queue for this shift.
  if (queueCandidates.length > 1) {
    orderedQueueCandidates = queueCandidates.slice().sort(function(a, b) {
      return getShiftQueueLoad(options.scheduledBreaks, options.shift, a) -
        getShiftQueueLoad(options.scheduledBreaks, options.shift, b);
    });
  }

  // Two passes (2026-11-25): first take a slot no one else on
  // this queue is using; only when every slot is taken do we
  // double up — never more than
  // MAX_CONCURRENT_BREAKS_PER_QUEUE on break at once. This
  // keeps existing agents' exact times while removing the
  // headcount cap: extra Morning Call agents share M1–M4 /
  // S1–S4 two at a time instead of failing generation.
  for (var maxAllowed = 1; maxAllowed <= MAX_CONCURRENT_BREAKS_PER_QUEUE; maxAllowed++) {
    for (var i = 0; i < options.availableSlots.length; i++) {
      var slot = options.availableSlots[i];
      var candidateOut = buildDateTime(options.scheduleDate, slot.start);
      var candidateBack = buildDateTime(options.scheduleDate, slot.end);

      if (!candidateOut || !candidateBack) {
        throw new Error(
          "Invalid break slot time for " + options.agent +
          " (" + slot.start + " - " + slot.end + ")"
        );
      }

      // 2026-11-30: never schedule a break outside shift hours.
      if (!isBreakWithinShiftHours(options.shift, options.scheduleDate, candidateOut, candidateBack)) {
        continue;
      }

      for (var q = 0; q < orderedQueueCandidates.length; q++) {
        var candidateQueue = orderedQueueCandidates[q];

        if (shouldEnforceQueueCoverage(options.shift)) {
          if (hasQueueCoverageConflict(
            options.scheduledBreaks,
            candidateQueue,
            candidateOut,
            candidateBack,
            maxAllowed,
            options.shift
          )) {
            continue;
          }
        }

        return {
          slot: slot,
          scheduledOut: candidateOut,
          scheduledBack: candidateBack,
          queue: candidateQueue
        };
      }
    }
  }

  // Daytime overflow fallback: create the next back-to-back slot
  // for the same queue so no agent is left without a break.
  if (shouldEnforceQueueCoverage(options.shift) && orderedQueueCandidates.length > 0) {
    var fallbackQueue = orderedQueueCandidates[0];

    var sameQueueBreaks = options.scheduledBreaks.filter(function(assignment) {
      return assignment.shift === options.shift &&
        normalizeQueueName(assignment.queue) === normalizeQueueName(fallbackQueue);
    });

    if (sameQueueBreaks.length > 0 && options.availableSlots.length > 0) {
      var firstSlot = options.availableSlots[0];
      var firstOut = buildDateTime(options.scheduleDate, firstSlot.start);
      var firstBack = buildDateTime(options.scheduleDate, firstSlot.end);

      if (firstOut && firstBack) {
        var durationMs = firstBack.getTime() - firstOut.getTime();
        var latestBack = sameQueueBreaks.reduce(function(maxBack, assignment) {
          return assignment.end.getTime() > maxBack.getTime() ? assignment.end : maxBack;
        }, sameQueueBreaks[0].end);

        var overflowOut = new Date(latestBack.getTime());
        var overflowBack = new Date(latestBack.getTime() + durationMs);

        var prefix = String(firstSlot.slot || options.shift.charAt(0)).charAt(0);
        // Highest index among the FIXED slots (not the count:
        // Morning has M0-M5, six slots but max index 5, so the
        // first overflow slot is M6, not M7).
        var maxSlotIndex = 0;
        options.availableSlots.forEach(function(fixedSlot) {
          var fixedIdx = parseInt(String(fixedSlot.slot || "").substring(1), 10);
          if (!isNaN(fixedIdx) && fixedIdx > maxSlotIndex) {
            maxSlotIndex = fixedIdx;
          }
        });

        options.scheduledBreaks.forEach(function(assignment) {
          if (assignment.shift !== options.shift) return;
          var slotText = String(assignment.slot || "").trim();
          if (slotText.charAt(0) !== prefix) return;

          var idx = parseInt(slotText.substring(1), 10);
          if (!isNaN(idx) && idx > maxSlotIndex) {
            maxSlotIndex = idx;
          }
        });

        // 2026-11-30: the appended slot must end by the shift
        // close AND respect the per-shift cap (an appended 3-4 PM
        // slot must not make 3 Morning agents on break at once).
        // If either fails, double up the latest in-window
        // OVERFLOW slot for this queue instead (same prefix,
        // fewer than MAX_CONCURRENT occupants) - fixed
        // staggered slots are never doubled by exact time, or
        // three agents would overlap at the edges.
        if (isBreakWithinShiftHours(options.shift, options.scheduleDate, overflowOut, overflowBack) &&
            !hasQueueCoverageConflict(options.scheduledBreaks, fallbackQueue, overflowOut, overflowBack, MAX_CONCURRENT_BREAKS_PER_QUEUE, options.shift)) {
          return {
            slot: {
              slot: prefix + String(maxSlotIndex + 1),
              start: "",
              end: ""
            },
            scheduledOut: overflowOut,
            scheduledBack: overflowBack,
            queue: fallbackQueue
          };
        }

        var doublable = null;
        sameQueueBreaks.forEach(function(assignment) {
          var slotText = String(assignment.slot || "").trim();
          if (slotText.charAt(0) !== prefix) return;
          var isFixedSlot = options.availableSlots.some(function(fixedSlot) {
            return fixedSlot.slot === slotText;
          });
          if (isFixedSlot) return;
          if (!isBreakWithinShiftHours(options.shift, options.scheduleDate, assignment.start, assignment.end)) return;
          var occupants = sameQueueBreaks.filter(function(b) {
            return b.start.getTime() === assignment.start.getTime() &&
              b.end.getTime() === assignment.end.getTime();
          }).length;
          if (occupants >= MAX_CONCURRENT_BREAKS_PER_QUEUE) return;
          if (!doublable || assignment.start.getTime() > doublable.start.getTime()) {
            doublable = assignment;
          }
        });

        if (doublable) {
          return {
            slot: {
              slot: doublable.slot,
              start: "",
              end: ""
            },
            scheduledOut: doublable.start,
            scheduledBack: doublable.end,
            queue: fallbackQueue
          };
        }

        // Nothing fits inside shift hours: fall through to
        // null so generation fails loudly naming the agent,
        // instead of silently scheduling a break after close.
      }
    }
  }

  return null;
}

/**
 * Agent status values — single source of truth.
 */
const STATUS = {
  ON_QUEUE: "On Queue",
  ON_BREAK: "On Break",
  BREAK_OVERDUE: "Break Overdue",
  ABSENT: "Absent",
  LOGGED_OUT: "Logged Out"
};

/**
 * Dashboard section ranges (on the "Dashboard" sheet).
 */
const DASHBOARD = {
  BREAK_MONITOR: "A24:H200",
  QUEUE_SHARE: "J14:N22",
  LATE_RETURNS: "A45:H70"
};

/**
 * Shared color constants.
 */
const COLORS = {
  HEADER_BG: "#0F4C81",
  HEADER_TEXT: "#FFFFFF",
  ALT_ROW: "#F8F9FA",
  BODY_BG: "#FFFFFF",
  SECTION_HEADER_BG: "#D9EAD3",
  LATE_HEADER_BG: "#C62828",
  LATE_HEADER_SUB: "#F4CCCC",
  OVERRIDE_HEADER_BG: "#F57C00",
  OVERRIDE_HEADER_SUB: "#FCE5CD"
};

/**
 * Sheet name constants — single source of truth for sheet references.
 */
const SHEETS = {
  DASHBOARD: "Dashboard",
  DAILY_OPS: "Daily Operations",
  AGENT_ROSTER: "Agent Roster",
  DAILY_SCHEDULE: "Daily Schedule",
  WEEKLY_SCHEDULE: "Weekly Schedule",
  SETTINGS: "Settings",
  NOTIFICATION_LOG: "Notification Log",
  DAILY_REPORT: "Daily Report"
};

/**
 * Maximum number of agent rows in Daily Operations.
 */
const MAX_OPS_ROWS = 500;

/**
 * Data starts at this row in Daily Operations (1-based).
 */
const OPS_DATA_START_ROW = 6;

/**
 * Data starts at this row in Agent Roster (1-based).
 */
const ROSTER_DATA_START_ROW = 2;

/**
 * Maximum roster rows to scan.
 */
const MAX_ROSTER_ROWS = 300;

/**
 * Maximum rows in the Weekly Schedule sheet.
 */
const MAX_WEEKLY_ROWS = 50;

/**
 * Data starts at this row in Weekly Schedule (1-based).
 */
const WEEKLY_DATA_START_ROW = 2;

/**
 * Allowed shift values for Weekly Schedule dropdown validation.
 */
const WEEKLY_SHIFTS = ["Morning", "Afternoon", "Night", "OFF", "Leave"];

/**
 * Converts a Date to minutes since midnight.
 * @param {Date} value
 * @returns {number|null}
 */
function toMinutes(value) {
  if (!(value instanceof Date)) return null;
  return value.getHours() * 60 + value.getMinutes();
}

/**
 * Checks if a value is a valid Date.
 * @param {*} value
 * @returns {boolean}
 */
function isValidDate(value) {
  return value instanceof Date && !isNaN(value);
}

/**
 * Builds a full DateTime from a base date and 12-hour time text.
 * Example: baseDate=2026-07-20, timeText="4:15 PM" => 2026-07-20 16:15
 *
 * @param {Date} baseDate
 * @param {string} timeText
 * @returns {Date|null}
 */
function buildDateTime(baseDate, timeText) {
  if (!isValidDate(baseDate) || !timeText) return null;

  var match = String(timeText).trim().match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (!match) return null;

  var hour = parseInt(match[1], 10);
  var minute = parseInt(match[2], 10);
  var period = match[3].toUpperCase();

  if (hour < 1 || hour > 12 || minute < 0 || minute > 59) return null;

  if (period === "AM") {
    if (hour === 12) hour = 0;
  } else {
    if (hour !== 12) hour += 12;
  }

  var dt = new Date(baseDate);
  dt.setHours(hour, minute, 0, 0);
  return dt;
}

/**
 * Normalizes queue names for safe equality checks.
 * @param {*} queue
 * @returns {string}
 */
function normalizeQueueName(queue) {
  return String(queue || "").trim().toLowerCase();
}

/**
 * Queue overlap enforcement applies to Morning/Afternoon only.
 * Night remains unchanged.
 * @param {string} shift
 * @returns {boolean}
 */
function shouldEnforceQueueCoverage(shift) {
  return shift !== "Night";
}

/**
 * Returns true when two break intervals overlap.
 * @param {Date} startA
 * @param {Date} endA
 * @param {Date} startB
 * @param {Date} endB
 * @returns {boolean}
 */
function breaksOverlap(startA, endA, startB, endB) {
  if (!isValidDate(startA) || !isValidDate(endA)) return false;
  if (!isValidDate(startB) || !isValidDate(endB)) return false;

  return startA.getTime() < endB.getTime() &&
    startB.getTime() < endA.getTime();
}

/**
 * Returns true when a queue already has too many overlapping
 * breaks for the candidate window. `maxAllowed` is how many
 * existing overlapping breaks are tolerated: 1 means a free
 * slot only (first pass), 2 means double up (second pass).
 * Defaults to MAX_CONCURRENT_BREAKS_PER_QUEUE.
 * The cap is per (queue, shift) (2026-11-30): Morning and
 * Afternoon are separate teams on the same platform, so a
 * Morning Clara break and an Afternoon Clara break at 3 PM
 * do not count against each other. Counting them together
 * capped Morning Clara at 10 agents even though its own
 * 11 AM-5 PM window holds 12 - a headcount restriction,
 * which Winner explicitly ruled out.
 * @param {Array<Object>} assignments
 * @param {string} queue
 * @param {Date} start
 * @param {Date} end
 * @param {number} maxAllowed
 * @param {string} shift
 * @returns {boolean}
 */
function hasQueueCoverageConflict(assignments, queue, start, end, maxAllowed, shift) {
  var queueKey = normalizeQueueName(queue);
  var limit = (typeof maxAllowed === "number" && maxAllowed > 0)
    ? maxAllowed
    : MAX_CONCURRENT_BREAKS_PER_QUEUE;

  var overlapping = 0;
  for (var i = 0; i < assignments.length; i++) {
    var assignment = assignments[i];
    if (shift && assignment.shift !== shift) continue;
    if (normalizeQueueName(assignment.queue) !== queueKey) continue;
    if (breaksOverlap(assignment.start, assignment.end, start, end)) {
      overlapping++;
      if (overlapping >= limit) return true;
    }
  }
  return false;
}

/**
 * Validates break capacity and queue coverage on a generated schedule.
 * Violation only when more than MAX_CONCURRENT_BREAKS_PER_QUEUE
 * agents of the same shift are on break at the same instant on
 * one queue — two sharing a slot is allowed (2026-11-25), three
 * is not. The cap is per (queue, shift): a Morning Clara break
 * and an Afternoon Clara break at 3 PM do not count against
 * each other (2026-11-30). Sweep-line check, so staggered
 * slots that merely touch at the edges do not count as
 * overlapping.
 * @param {Array<Object>} assignments
 */
function validateGeneratedBreakAssignments(assignments) {
  var byQueue = {};
  assignments.forEach(function(a) {
    if (!shouldEnforceQueueCoverage(a.shift)) return;
    var key = normalizeQueueName(a.queue) + "|" + a.shift;
    if (!byQueue[key]) byQueue[key] = [];
    byQueue[key].push(a);
  });

  Object.keys(byQueue).forEach(function(key) {
    var list = byQueue[key];
    var events = [];
    list.forEach(function(a) {
      events.push({ t: a.start.getTime(), d: 1, agent: a.agent });
      events.push({ t: a.end.getTime(), d: -1, agent: a.agent });
    });
    // Ends before starts at equal times: back-to-back is not overlap.
    events.sort(function(x, y) { return x.t - y.t || x.d - y.d; });
    var concurrent = 0;
    for (var i = 0; i < events.length; i++) {
      concurrent += events[i].d;
      if (concurrent > MAX_CONCURRENT_BREAKS_PER_QUEUE) {
        throw new Error(
          "Queue coverage violated for queue '" + list[0].queue +
          "': more than " + MAX_CONCURRENT_BREAKS_PER_QUEUE +
          " agents on break at once (around " + events[i].agent + ")."
        );
      }
    }
  });
}

/**
 * Returns a formatted status string with emoji for the dashboard.
 * @param {string} status
 * @returns {string}
 */
function formatStatus(status) {
  switch (status) {
    case STATUS.ON_QUEUE:
      return "🟢 On Queue";
    case STATUS.ON_BREAK:
      return "🟡 On Break";
    case STATUS.BREAK_OVERDUE:
      return "🔴 Break Overdue";
    case STATUS.ABSENT:
      return "⚫ Absent";
    case STATUS.LOGGED_OUT:
      return "⚪ Logged Out";
    default:
      return status;
  }
}

/**
 * Returns a sheet by name, or throws if not found.
 * @param {SpreadsheetApp.Spreadsheet} ss
 * @param {string} name — use SHEETS constant
 * @returns {SpreadsheetApp.Sheet}
 */
function getSheetOrThrow(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    throw new Error('Sheet "' + name + '" not found.');
  }
  return sheet;
}
