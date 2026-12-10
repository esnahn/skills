---
name: calendar-from-text
description: Turn natural-language text into a calendar event and add it to the user's calendar. Use when the user pastes text that contains a date or time, or asks to add an event to their calendar.
---

# Calendar from text

Extract the event from the user's text and add it to their calendar right away, using the calendar tool this session has. Work from the text as given: a short summary after the event is added replaces confirmation questions.

## 1. Extract the event

From the text, find the title, start date and time, end date and time, location, and details (notes, attendees).

- Convert relative dates ("tomorrow", "next Wednesday") to absolute dates (`YYYY-MM-DD`) from today's date.
- With no end time, set the end to **one hour** after the start.
- Ask a short question only when the text has no date or time at all to infer from.

Done: the event has a title, a start, and an end.

## 2. Add it to the calendar

Create the event with the session's calendar tool. If the session has no calendar tool, skip to step 3 and say the event was not added, so the user can add it by hand.

Done: the event exists in the calendar, or the user knows it was not added.

## 3. Report

Reply in the conversation's language, in this format, leaving out a line that has no value:

- **Event:** [title]
- **When:** [YYYY-MM-DD HH:MM – HH:MM]
- **Where:** [location]
- **Notes:** [details]
