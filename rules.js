/**
 * ==========================================================
 * BUSINESS RULES
 * ==========================================================
 * Break window definitions per shift.
 * Used by Automation.js to determine if an agent is within
 * the approved break window.
 */

/** Break windows by shift (24-hour format, start inclusive, end exclusive). */
var BREAK_WINDOWS = {
  // Harmony pattern (2026-12-13): Morning breaks start
  // 11:00 AM-3:00 PM (Call firsts 11:00 AM-1:00 PM,
  // seconds 1:30-3:30 PM, Clara/Email hourly 11 AM-3 PM).
  // The window runs to the 5:00 PM close so a late
  // overflow start never demands an override.
  Morning:    { start: 11, end: 17 },
  // Afternoon breaks end by 5:00 PM at the latest
  // (2026-12-21, Winner): hourly slots 12:00-5:00 PM,
  // so starts run 12:00-4:00 PM. A start at or after
  // 5:00 PM is off-pattern and asks for an override.
  Afternoon:  { start: 12, end: 17 },
  // Night rests are staggered 12:00-3:00 AM and
  // 3:00-6:00 AM, so the window opens at midnight.
  Night:      { start: 0,  end: 6  }
};

/**
 * Checks if the current time is within the approved break
 * window for the given shift.
 * @param {string} shift — "Morning", "Afternoon", or "Night"
 * @returns {boolean}
 */
function isWithinBreakWindow(shift) {

  var rule = BREAK_WINDOWS[shift];

  if (!rule) return false;

  var now = new Date();
  var hour = now.getHours();

  return hour >= rule.start && hour < rule.end;
}