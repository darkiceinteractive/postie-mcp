import { CALENDAR_SCOPES, CALENDAR_TOOLS, MS_CALENDAR_SCOPES, ZOHO_CALENDAR_SCOPES } from "../calendar-tools";
import type { Area } from "../areas";
import { availableInRegion } from "../zoho-client";

export const calendar: Area = {
  id: "calendar",
  eligible: availableInRegion("calendar"),
  label: "Calendar",
  description: "Read calendars and events, find free time, and change events. Needed for the Calendar, Calendar changes and Invites switches.",
  scopes: { google: [CALENDAR_SCOPES.read, CALENDAR_SCOPES.events], microsoft: [MS_CALENDAR_SCOPES.read, MS_CALENDAR_SCOPES.readWrite], zoho: [ZOHO_CALENDAR_SCOPES.calendar, ZOHO_CALENDAR_SCOPES.events] },
  groups: [
    { id: "calendar", label: "Calendar", description: "List calendars and events, find free time", defaultOn: true },
    { id: "calendar_edit", label: "Calendar changes", description: "Create, change and delete events with no guests", defaultOn: true },
    { id: "invite", label: "Invites", description: "events with guests, and replies to invitations", defaultOn: false },
  ],
  tools: CALENDAR_TOOLS,
};
