/**
 * ==========================================================
 * SCHEDULER
 * ==========================================================
 * Generates a daily break schedule by auto-assigning
 * staggered break slots per agent.
 *
 * Business logic:
 *   - Morning shift: fixed break slots M1–M5 (12:00–2:00 PM)
 *     plus M0 11:00 AM–12:00 PM, listed last so existing
 *     agents keep M1/M5 and M0 is only used once M1/M5 are
 *     full (2026-11-30: with 11 agents on Morning Clara the
 *     12:00–5:00 PM window could not hold them all)
 *   - Afternoon shift: 5 fixed break slots (A1–A5)
 *   - Night shift: 1 fixed break slot (N1)
 *   - No break starts before the shift starts or ends after
 *     it closes: Morning 8 AM–5 PM, Afternoon 11 AM–8 PM,
 *     Night 8 PM–8 AM (2026-11-30)
 *   - Queue assignment: Uses Agent Roster queue (or all queues only when roster value is Auto)
 *   - Break slots: max 2 agents on break at once per queue
 *     per shift (a free slot is preferred; doubling up only
 *     when every slot is taken, 2026-11-25 — no headcount
 *     cap per queue; Morning and Afternoon on the same
 *     platform count separately, 2026-11-30)
 *   - Never more than 2 overlapping breaks on the same queue
 *     in the same shift
 */

/**
 * Break slot definitions per shift.
 * Times are stored as strings for sheet display.
 */
var BREAK_SLOTS = {

  Morning: [
    { slot: "M1", start: "12:00 PM", end: "1:00 PM" },
    { slot: "M2", start: "12:15 PM", end: "1:15 PM" },
    { slot: "M3", start: "12:30 PM", end: "1:30 PM" },
    { slot: "M4", start: "12:45 PM", end: "1:45 PM" },
    { slot: "M5", start: "1:00 PM",  end: "2:00 PM" },
    // Listed last on purpose: M1–M5 are tried first, so the
    // agents already on them keep their times and M0 only
    // fills once M1/M5 are taken (2026-11-30).
    { slot: "M0", start: "11:00 AM", end: "12:00 PM" }
  ],

  Afternoon: [
    { slot: "A1", start: "3:00 PM", end: "4:00 PM" },
    { slot: "A2", start: "3:15 PM", end: "4:15 PM" },
    { slot: "A3", start: "3:30 PM", end: "4:30 PM" },
    { slot: "A4", start: "3:45 PM", end: "4:45 PM" },
    { slot: "A5", start: "4:00 PM", end: "5:00 PM" }
  ],

  Night: [
    { slot: "N1", start: "3:00 AM", end: "6:00 AM" }
  ]
};


/**
 * Legacy entrypoint kept for compatibility.
 * Daily schedule generation now always uses Weekly Schedule as the source.
 */
function generateDailySchedule() {
  generateFromWeeklySchedule(0);
}