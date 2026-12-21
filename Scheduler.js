/**
 * ==========================================================
 * SCHEDULER
 * ==========================================================
 * Generates a daily break schedule by auto-assigning
 * break slots per agent. The full rule set for machine
 * and human is in RULES.md; the short version:
 *
 *   - Shifts: Morning 8 AM-5 PM, Afternoon 11 AM-8 PM,
 *     Night 8 PM-8 AM. No break starts before the shift
 *     starts, and every break ends strictly before the
 *     shift closes.
 *   - No two agents on the same queue on break at the
 *     same time, peak or not, within each shift
 *     (2026-12-13; within-shift since Afternoon breaks
 *     moved to end by 5:00 PM, 2026-12-21).
 *     Call-family queues count as one queue. Clara is
 *     the one coverage exception: up to 3 at once,
 *     sitting at 2 in practice. Peak mode gets no
 *     exception (see Utilities.js).
 *   - Harmony patterns, back to back so breaks never
 *     collide: Morning 11 AM-4 PM in hourly slots (Call
 *     uses 30-minute slots, Utilities.js), Afternoon
 *     hourly slots ending by 5:00 PM at the latest
 *     (2026-12-21, Winner: no Afternoon break runs
 *     close to the 8:00 PM close), Night rests
 *     staggered 12-3 AM and 3-6 AM, one at a time.
 *   - Queue assignment comes from the Agent Roster (or
 *     all queues only when the roster value is Auto).
 *   - If no slot fits an agent under these rules,
 *     generation stops and names the agent. It never
 *     silently breaks a rule to fit someone in.
 */

/**
 * Break slot definitions per shift.
 * Times are stored as strings for sheet display.
 */
var BREAK_SLOTS = {

  Morning: [
    { slot: "M1", start: "11:00 AM", end: "12:00 PM" },
    { slot: "M2", start: "12:00 PM", end: "1:00 PM" },
    { slot: "M3", start: "1:00 PM", end: "2:00 PM" },
    { slot: "M4", start: "2:00 PM", end: "3:00 PM" },
    { slot: "M5", start: "3:00 PM", end: "4:00 PM" }
  ],

  // Afternoon breaks end by 5:00 PM at the latest
  // (2026-12-21, Winner). Listed in fill order: mid-shift
  // slots first, earliest slots last.
  Afternoon: [
    { slot: "A3", start: "2:00 PM", end: "3:00 PM" },
    { slot: "A4", start: "3:00 PM", end: "4:00 PM" },
    { slot: "A5", start: "4:00 PM", end: "5:00 PM" },
    { slot: "A2", start: "1:00 PM", end: "2:00 PM" },
    { slot: "A1", start: "12:00 PM", end: "1:00 PM" }
  ],

  Night: [
    { slot: "N1", start: "12:00 AM", end: "3:00 AM" },
    { slot: "N2", start: "3:00 AM", end: "6:00 AM" }
  ]
};


/**
 * Legacy entrypoint kept for compatibility.
 * Daily schedule generation now always uses Weekly Schedule as the source.
 */
function generateDailySchedule() {
  generateFromWeeklySchedule(0);
}