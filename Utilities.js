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
 * The Clara channel queues (2026-12-15, Winner) come in
 * two forms, so an agent can be put on either: standalone
 * (only that Clara queue, without calls — own queue, one
 * on break at a time, Morning 60-minute break like Clara)
 * or Calls/Clara paired (calls plus that Clara queue —
 * call-family: Morning 2x30 pattern, count with the Call
 * queue under the no-two rule).
 */
const QUEUES = [
  "Call",
  "Email",
  "Clara",
  "Clara - Former eBanqo",
  "Clara for Mobile App",
  "Clara for Self Service",
  "Clara for WhatsApp",
  "Clara Mobile App v2",
  "Ebanqo",
  "Calls/Clara/Emails",
  "Calls/Clara",
  "Calls/Clara - Former eBanqo",
  "Calls/Clara for Mobile App",
  "Calls/Clara for Self Service",
  "Calls/Clara for WhatsApp",
  "Calls/Clara Mobile App v2",
  "Email/Calls",
  "Training"
];

/**
 * Dashboard section rows for the right-hand column
 * (J:N), derived from the queue count so adding queues
 * can never make Queue Share overwrite Break Overdue
 * again (2026-12-15: 13 queues pushed Queue Share into
 * the old Break Overdue rows 24-25). Queue Share title
 * is row 13, headers 14, one data row per queue from
 * row 15. Break Overdue and Supervisor Overrides sit
 * below it with the original gaps.
 */
function dashboardSectionRows() {
  var queueShareLast = 14 + QUEUES.length;
  var overdueTitle = queueShareLast + 4;
  return {
    queueShareLast: queueShareLast,
    overdueTitle: overdueTitle,
    overdueHeaders: overdueTitle + 1,
    overdueData: overdueTitle + 2,
    overridesTitle: overdueTitle + 17,
    overridesHeaders: overdueTitle + 18
  };
}

/**
 * Morning Call agents get TWO 30-minute breaks, not one
 * (2026-11-10, Winner): every other queue gets a full
 * 60 minutes in one block, but Morning Call only got a
 * single 30-minute slot — the second 30 minutes was
 * never allotted. Afternoon Call already gets 60 minutes
 * in one block, so this is Morning Call only.
 *
 * Harmony pattern (2026-12-13, Winner's no-two rule: no
 * two agents on the same queue on break at the same
 * time). First breaks run back to back late morning and
 * second breaks follow in the same order, so exactly
 * one Call agent is on break at any moment from 11:00 AM
 * to 4:00 PM and each agent's second break lands about
 * 2 hours after their first ends:
 *   First:  M1 11:00-11:30 AM, M2 11:30 AM-12:00 PM,
 *           M3 12:00-12:30 PM, M4 12:30-1:00 PM,
 *           M5 1:00-1:30 PM.
 *   Second: S1 1:30-2:00 PM, S2 2:00-2:30 PM,
 *           S3 2:30-3:00 PM, S4 3:00-3:30 PM,
 *           S5 3:30-4:00 PM.
 * Capacity is 5 Morning Call agents: a 6th would need
 * 360 minutes of breaks in the 359-minute window before
 * the 5:00 PM close, so generation fails loudly naming
 * the agent instead of doubling a slot.
 */
const MORNING_CALL_BREAK_SLOTS = [
  { slot: "M1", start: "11:00 AM", end: "11:30 AM" },
  { slot: "M2", start: "11:30 AM", end: "12:00 PM" },
  { slot: "M3", start: "12:00 PM", end: "12:30 PM" },
  { slot: "M4", start: "12:30 PM", end: "1:00 PM" },
  { slot: "M5", start: "1:00 PM", end: "1:30 PM" }
];

const MORNING_CALL_SECOND_BREAK_SLOTS = [
  { slot: "S1", start: "1:30 PM", end: "2:00 PM" },
  { slot: "S2", start: "2:00 PM", end: "2:30 PM" },
  { slot: "S3", start: "2:30 PM", end: "3:00 PM" },
  { slot: "S4", start: "3:00 PM", end: "3:30 PM" },
  { slot: "S5", start: "3:30 PM", end: "4:00 PM" }
];

/**
 * PEAK COVER MODE (2026-12-10, Winner): a rare, special-occasion
 * toggle for days when the Lagos team is unavailable and the Abuja
 * team covers the whole queue. While it is ON, nobody on Calls
 * takes a break during the peak window, 11:00 AM-2:00 PM, so the
 * phones stay covered. Agents on Clara (chats) and Email are not
 * affected — their breaks still run inside the peak window.
 *
 * How it works, Morning Call only (Afternoon Call breaks
 * start 4:00 PM, after the peak window; Night never
 * touches 11 AM-2 PM):
 *   - The no-two rule holds in peak mode too (2026-12-13,
 *     Winner: peak absolute). Morning Call agents take ONE
 *     30-minute break each, back to back, one at a time:
 *     P1 2:00-2:30 PM, P2 2:30-3:00 PM, P3 3:00-3:30 PM,
 *     P4 3:30-4:00 PM, P5 4:00-4:30 PM. There is no second
 *     break in peak mode: 5 agents' full 60 minutes is 300
 *     minutes of breaks, and the window after 2:00 PM holds
 *     only 179, so two-at-a-time or a second break would
 *     break the rule.
 *   - Capacity: peak mode fits up to 5 Morning Call agents
 *     (the most on any day of the 7-13 Dec week is 5, Friday).
 *     A 6th agent's break would end at the 5:00 PM close,
 *     which the strict close rule forbids, so generation
 *     fails loudly naming the agent — switch the toggle
 *     back off if that ever happens.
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
 * BREAK COVERAGE RULES (2026-12-13, Winner) — the full
 * rule set for machine and human is in RULES.md.
 *
 * No two agents on the same queue are on break at the
 * same time, peak period or not, within a shift: a
 * Morning break and an Afternoon break on the same
 * queue never overlap either. Call-family queues (Call,
 * Calls/Clara, Calls/Clara/Emails, Email/Calls) count
 * as one queue because they all work the phones; Clara
 * and Email are their own queues.
 *
 * One exception, by coverage: Clara carries more agents
 * than every other queue (8-9 on Morning alone), so
 * Clara may have 2, or even 3, on break at once on
 * weekdays. Assignment still prefers the emptiest slot,
 * so Clara sits at 2 in practice and only reaches 3
 * when Clara headcount forces it.
 *
 * Peak Cover Mode gets no exception (2026-12-13, Winner:
 * peak absolute). Peak Call breaks shrink to a single
 * 30 minutes so the no-two rule still holds after
 * 2:00 PM. See the Peak Cover Mode note above.
 */
function coverageKey(queue) {
  return isCallFamilyQueue(queue) ? "call" : normalizeQueueName(queue);
}

/**
 * How many agents of this queue may be on break at the
 * same instant. Clara 3 by coverage; every other queue
 * 1, peak period or not (the no-two rule).
 */
function maxConcurrentForQueue(queue, shift) {
  // Night is one agent resting at a time across ALL
  // queues (2026-12-21, Winner): 12-3 AM and 3-6 AM,
  // Clara included. The Clara 3-at-once exception is
  // daytime only.
  var base = shift === "Night" ? 1
    : coverageKey(queue) === "clara" ? 3 : 1;
  // Overrides are per coverage group AND shift
  // (2026-12-21): a Morning queue over capacity must
  // never loosen the Night limit — two Night agents on
  // the same queue still rest one at a time, 12-3 AM
  // and 3-6 AM.
  var override = shift
    ? COVERAGE_CAP_OVERRIDES[coverageKey(queue) + "|" + shift]
    : null;
  return override && override > base ? override : base;
}

/**
 * Per-generation cap overrides by coverage group, set by
 * the generator from the day's headcount (2026-12-21).
 * Empty outside generation; runtime Start Break computes
 * its cap from today's headcount instead.
 */
var COVERAGE_CAP_OVERRIDES = {};

function setCoverageCapOverrides(overrides) {
  COVERAGE_CAP_OVERRIDES = overrides || {};
}

/**
 * The no-two rule scales with coverage (2026-12-21,
 * Winner): one agent per queue on break at a time
 * (Clara 3) WHILE the headcount fits the break slots.
 * When more agents are put on a queue than the slots
 * hold — e.g. Clara down and many agents moved to
 * Calls — the limit rises just enough that everyone
 * still gets their breaks: Morning slots 5 (first and
 * second breaks, peak 5), Afternoon 5 (hourly, ending
 * by 5:00 PM), Night 2. Ten Morning Call agents = 2 on
 * break at a time, leaving 8 on the phones; generation
 * never fails on capacity. The limit is per shift: a
 * crowded Morning never loosens Night.
 */
function coverageCapFor(queue, shift, headcount) {
  var base = shift === "Night" ? 1
    : coverageKey(queue) === "clara" ? 3 : 1;
  var slots = shift === "Night" ? 2 : 5;
  var needed = Math.ceil((headcount || 0) / slots);
  return needed > base ? needed : base;
}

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
 * Call-family queues: "Call" itself, "Email/Calls", and
 * every "Calls/..." combined queue, including the Clara
 * channels paired with Calls. They all use the Morning
 * Call 30-minute pattern when on Morning shift and count
 * as one queue under the no-two rule.
 */
function isCallFamilyQueue(queue) {
  var queueKey = normalizeQueueName(queue);
  return queueKey === "call" ||
    queueKey === "email/calls" ||
    queueKey.indexOf("calls/") === 0;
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

  // Peak absolute applies to Afternoon Call too
  // (2026-12-21): Afternoon slots now run 12:00-5:00 PM,
  // so in peak mode Call agents only get slots starting
  // at or after 2:00 PM, outside the peak window.
  if (shift === "Afternoon" && isCallFamilyQueue(queue) && isPeakCoverModeOn()) {
    return (BREAK_SLOTS[shift] || []).filter(function(slot) {
      return slot.start === "2:00 PM" || slot.start === "3:00 PM" ||
        slot.start === "4:00 PM";
    });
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
    // Peak absolute (2026-12-13): one 30-minute break only,
    // no second break while Peak Cover Mode is on.
    if (isPeakCoverModeOn()) {
      return [];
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

  // Passes by crowding (2026-12-13): first take a slot no
  // one else on this queue is using; only when every slot
  // is taken do we share, and never beyond the queue's
  // limit (maxConcurrentForQueue: Clara 3, everything
  // else 1 — the no-two rule). This keeps breaks as
  // spread out as the headcount allows.
  var maxPasses = 1;
  orderedQueueCandidates.forEach(function(candidateQueue) {
    var cap = maxConcurrentForQueue(candidateQueue, options.shift);
    if (cap > maxPasses) maxPasses = cap;
  });
  for (var maxAllowed = 1; maxAllowed <= maxPasses; maxAllowed++) {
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

        if (maxAllowed > maxConcurrentForQueue(candidateQueue, options.shift)) {
          continue;
        }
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
  if (orderedQueueCandidates.length > 0) {
    var fallbackQueue = orderedQueueCandidates[0];
    var fallbackCap = maxConcurrentForQueue(fallbackQueue, options.shift);

    var sameQueueBreaks = options.scheduledBreaks.filter(function(assignment) {
      if (assignment.shift !== options.shift) return false;
      // Night rests stagger across all queues (2026-12-21).
      if (options.shift === "Night") return true;
      return coverageKey(assignment.queue) === coverageKey(fallbackQueue);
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

        // The appended slot must end strictly before the
        // shift close (2026-11-30) AND respect the queue's
        // limit. If either fails, share the latest in-window
        // OVERFLOW slot for this queue instead (same prefix,
        // fewer occupants than the limit) — fixed slots are
        // never shared by exact time here, because the pass
        // loop above already had its chance at them.
        // Afternoon overflow must still end by 5:00 PM
        // (2026-12-21): never append a 5-6 or 6-7 PM slot.
        var overflowEndsInWindow = options.shift !== "Afternoon" ||
          overflowBack.getHours() < 17 ||
          (overflowBack.getHours() === 17 && overflowBack.getMinutes() === 0);
        if (overflowEndsInWindow &&
            isBreakWithinShiftHours(options.shift, options.scheduleDate, overflowOut, overflowBack) &&
            !hasQueueCoverageConflict(options.scheduledBreaks, fallbackQueue, overflowOut, overflowBack, fallbackCap, options.shift)) {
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
          if (occupants >= fallbackCap) return;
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

        // Last resort (2026-12-21, Winner): never leave an
        // agent without a break and never fail generation
        // because a queue is over capacity. Share the
        // emptiest in-window slot; the cap override rises
        // to match so validation agrees. Breaks still stay
        // inside shift hours.
        var emptiest = null;
        options.availableSlots.forEach(function(slot) {
          var out = buildDateTime(options.scheduleDate, slot.start);
          var back = buildDateTime(options.scheduleDate, slot.end);
          if (!out || !back) return;
          if (!isBreakWithinShiftHours(options.shift, options.scheduleDate, out, back)) return;
          var occupants = sameQueueBreaks.filter(function(b) {
            return breaksOverlap(b.start, b.end, out, back);
          }).length;
          if (!emptiest || occupants < emptiest.occupants) {
            emptiest = { slot: slot, out: out, back: back, occupants: occupants };
          }
        });
        if (emptiest) {
          var fallbackKey = coverageKey(fallbackQueue) + "|" + options.shift;
          var neededCap = emptiest.occupants + 1;
          if (!COVERAGE_CAP_OVERRIDES[fallbackKey] ||
              COVERAGE_CAP_OVERRIDES[fallbackKey] < neededCap) {
            COVERAGE_CAP_OVERRIDES[fallbackKey] = neededCap;
          }
          return {
            slot: emptiest.slot,
            scheduledOut: emptiest.out,
            scheduledBack: emptiest.back,
            queue: fallbackQueue
          };
        }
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
 * slot only (first pass), 2 means share with one other
 * agent, and so on up to the queue's limit. Defaults to
 * maxConcurrentForQueue(queue).
 * Counting is by coverage group within the shift
 * (2026-12-13, Winner's no-two rule): a Morning break and
 * an Afternoon break on the same queue never overlap.
 * @param {Array<Object>} assignments
 * @param {string} queue
 * @param {Date} start
 * @param {Date} end
 * @param {number} maxAllowed
 * @returns {boolean}
 */
function hasQueueCoverageConflict(assignments, queue, start, end, maxAllowed, shift) {
  var key = coverageKey(queue);
  var limit = (typeof maxAllowed === "number" && maxAllowed > 0)
    ? maxAllowed
    : maxConcurrentForQueue(queue, shift);

  var overlapping = 0;
  for (var i = 0; i < assignments.length; i++) {
    var assignment = assignments[i];
    // Night: one agent rests at a time across all queues
    // (2026-12-21, Winner), so every Night break counts,
    // whatever queue it is on.
    if (shift !== "Night" && coverageKey(assignment.queue) !== key) continue;
    // No-two applies within a shift (2026-12-21):
    // Afternoon breaks end by 5:00 PM, inside the
    // Morning break window, so Morning and Afternoon
    // agents on the same queue may break at the same
    // time; within each shift the limit holds. Night
    // never overlaps the day shifts.
    if (shift && assignment.shift !== shift) continue;
    if (breaksOverlap(assignment.start, assignment.end, start, end)) {
      overlapping++;
      if (overlapping >= limit) return true;
    }
  }
  return false;
}

/**
 * Validates the break coverage rules on a generated schedule
 * (2026-12-13): at any instant, no queue may have more
 * agents on break than its limit (maxConcurrentForQueue:
 * Clara 3, everything else 1). Counting is by
 * coverage group within each shift, Night included.
 * Sweep-line check, so back-to-back breaks that merely
 * touch at the edges do not count as overlapping.
 * @param {Array<Object>} assignments
 */
function validateGeneratedBreakAssignments(assignments) {
  var byQueue = {};
  assignments.forEach(function(a) {
    // Night is one group across all queues (2026-12-21):
    // only one Night agent rests at a time.
    var key = a.shift === "Night"
      ? "night|Night"
      : coverageKey(a.queue) + "|" + a.shift;
    if (!byQueue[key]) byQueue[key] = [];
    byQueue[key].push(a);
  });

  Object.keys(byQueue).forEach(function(key) {
    var list = byQueue[key];
    var events = [];
    list.forEach(function(a) {
      events.push({ t: a.start.getTime(), d: 1, agent: a.agent, shift: a.shift });
      events.push({ t: a.end.getTime(), d: -1, agent: a.agent, shift: a.shift });
    });
    // Ends before starts at equal times: back-to-back is not overlap.
    events.sort(function(x, y) { return x.t - y.t || x.d - y.d; });
    var concurrent = 0;
    for (var i = 0; i < events.length; i++) {
      concurrent += events[i].d;
      // Limit is per shift (2026-12-21): the break that
      // starts is judged against its own shift's limit.
      var limit = maxConcurrentForQueue(list[0].queue, events[i].shift);
      if (events[i].d > 0 && concurrent > limit) {
        throw new Error(
          "Queue coverage violated for queue '" + list[0].queue +
          "': more than " + limit +
          " agent(s) on break at once (around " + events[i].agent + ")."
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
