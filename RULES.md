# Break Rules — CDFC Team Lead Dashboard

Set by Winner, 13 December 2026. These rules bind everyone:
the dashboard when it generates a schedule, and every team lead
and agent when breaks are started by hand. If a rule cannot be
kept, generation stops and names the agent. Nobody silently
breaks a rule to fit someone in.

## The shifts

- Morning: 8:00 AM – 5:00 PM
- Afternoon: 11:00 AM – 8:00 PM
- Night: 8:00 PM – 8:00 AM

No break starts before the shift starts. Every break ends
strictly before the shift closes, so the agent is back at work
before close. A break ending exactly at close is not allowed.

## The no-two rule

No two agents on the same queue are on break at the same time,
peak period or not. This counts within each shift: Afternoon
breaks end by 5:00 PM, inside the Morning break window, so a
Morning and an Afternoon agent on the same queue may break at
the same time, but within Morning, within Afternoon, and
within Night the limit always holds.

Call-family queues — Call, Email/Calls, and every Calls/Clara
queue, including each Clara channel paired with Calls
(Calls/Clara - Former eBanqo, Calls/Clara for Mobile App,
Calls/Clara for Self Service, Calls/Clara for WhatsApp,
Calls/Clara Mobile App v2) — count as one queue, because they
all work the phones. Clara (chats), Email, and each standalone
Clara channel (Clara - Former eBanqo, Clara for Mobile App,
Clara for Self Service, Clara for WhatsApp, Clara Mobile
App v2 — only that queue, without calls) are their own
queues, one agent on break at a time. An agent paired with
Calls counts toward the Morning Call capacity of 5.

The limit scales with coverage: when more agents are put on
a queue than its break slots hold — for example Clara is
down and many agents move to Calls — the limit rises just
enough that everyone still gets their breaks (10 Morning
Call agents = 2 on break at a time, 8 still on the phones).
Generation never fails because a queue is over capacity;
the no-two limit holds whenever the headcount fits.

One exception, by coverage: **Clara** carries more agents than
every other queue, so Clara may have 2, or even 3, agents on
break at once on weekdays, especially when Clara coverage is
high. The dashboard still spreads Clara breaks as evenly as it
can, so Clara sits at 2 in practice and only reaches 3 when
Clara headcount forces it.

Every other queue, at all times, peak period included: one
agent on break, maximum.

## Break lengths

- Morning Call: two 30-minute breaks. The second starts about
  2 hours after the first ends.
- Clara, Email, and every Afternoon agent: one 60-minute break.
- Night: one 3-hour rest.

## The harmony patterns

Breaks run back to back, one after another, so they never
collide:

- **Morning Call**: first breaks 11:00 AM – 1:30 PM in
  30-minute slots (M1–M5), second breaks 1:30 – 4:00 PM in
  the same order (S1–S5). Exactly one Call agent is on break
  at any moment from 11:00 AM to 4:00 PM.
- **Morning Clara / Email**: hourly slots 11:00 AM – 4:00 PM
  (M1–M5).
- **Afternoon** (every queue): hourly slots 12:00 – 5:00 PM
  (A1–A5, filled mid-shift first: 2:00–3:00, 3:00–4:00,
  4:00–5:00, then 1:00–2:00, 12:00–1:00). No Afternoon
  break ends after 5:00 PM — nothing runs close to the
  8:00 PM close.
- **Night**: rests staggered 12:00 – 3:00 AM (N1) and
  3:00 – 6:00 AM (N2). Only one Night agent rests at a time,
  whatever queues the night agents are on.

## Peak Cover Mode

For rare days when the Lagos team is unavailable and Abuja
covers the whole queue. Team Lead menu → Peak Cover Mode.

While it is on, nobody on Calls breaks between 11:00 AM and
2:00 PM, and the no-two rule still holds — peak is absolute.
Morning Call agents take one 30-minute break each, back to
back, one at a time, 2:00 – 4:30 PM (P1–P5). There is no
second break in peak mode: the full 60 minutes cannot fit one
at a time after 2:00 PM. Clara and Email breaks are not
affected.

The toggle changes the next generated schedule only. Toggle
first, then generate. Turning it off and regenerating restores
the normal pattern exactly.

## Capacities the rules allow

One-at-a-time capacities (Clara 3-at-once). Beyond these
numbers the limit scales up just enough that everyone still
gets their breaks — generation never fails on capacity. The
limit is per shift: a crowded Morning never loosens Night,
so two same-queue night agents always rest one at a time.

- Morning Call: 5 agents one-at-a-time (10 at 2-at-once,
  15 at 3-at-once).
- Morning Clara: 15 agents at 3-at-once; sits at 2-at-once up
  to 10 agents.
- Morning Email: 5 agents one-at-a-time.
- Afternoon: 5 agents per queue one-at-a-time (Clara 15, at
  3-at-once).
- Night: 2 agents per queue one-at-a-time (Clara 6, at
  3-at-once).
- Peak mode Morning Call: 5 agents one-at-a-time.

## Rules for people

- Never send two agents of the same queue on break together,
  overrides included, peak period included. The only
  exception is Clara (up to 3).
- Start Break on the dashboard enforces the same limits and
  refuses a start that would break them.
- A break starting outside its shift's pattern window asks for
  a supervisor override, and the override is recorded.
- Queue assignments (who sits on Calls, who sits on Clara)
  follow the campaign's needs and are the Team Lead's call.
  The dashboard fits breaks to that split; it never decides
  the split.
