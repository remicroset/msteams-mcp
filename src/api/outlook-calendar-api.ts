/**
 * Outlook calendar client (read, create, delete) using the Outlook Web (OWA) API.
 *
 * The Teams calendar API used by calendar-api.ts is read-only and hides personal
 * appointments. Outlook Web exposes the full calendar at
 * outlook.office.com/owa/service.svc, authenticated with a Bearer token that the
 * Outlook Web page obtains from the same Microsoft session as Teams.
 *
 * How it works: a headless browser opens Outlook Web with the persistent profile,
 * captures the Authorization header of the page's own service.svc calls, then
 * replays OWA actions from inside the page (same origin, same cookies).
 * No Graph consent and no Entra app registration are needed. The API is internal
 * and undocumented, so it can change without notice.
 *
 * OWA actions take their JSON request in the `x-owa-urlpostdata` header (URL-encoded).
 */

import type { Page } from 'playwright';
import { createBrowserContext, closeBrowser } from '../browser/context.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import * as log from '../utils/logger.js';

const OUTLOOK_CALENDAR_URL = 'https://outlook.office.com/calendar/view/day';
const TOKEN_WAIT_MS = 45_000;

/** IANA zone -> Windows zone id used by Exchange. Extend as needed. */
const WINDOWS_TIMEZONES: Record<string, string> = {
  'America/Toronto': 'Eastern Standard Time',
  'America/New_York': 'Eastern Standard Time',
  'America/Montreal': 'Eastern Standard Time',
  'America/Chicago': 'Central Standard Time',
  'America/Denver': 'Mountain Standard Time',
  'America/Los_Angeles': 'Pacific Standard Time',
  'Europe/London': 'GMT Standard Time',
  'Europe/Paris': 'Romance Standard Time',
  'UTC': 'UTC',
};

/** Time zone for event wall-clock times. Override with MSTEAMS_OUTLOOK_TIMEZONE (IANA name). */
function getTimeZone(): { iana: string; windows: string } {
  const iana = process.env.MSTEAMS_OUTLOOK_TIMEZONE || 'America/Toronto';
  return { iana, windows: WINDOWS_TIMEZONES[iana] ?? 'Eastern Standard Time' };
}

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

export interface OutlookEvent {
  /** Item id (pass to teams_delete_event). */
  id: string;
  /** Change key (pass to teams_delete_event). */
  changeKey: string;
  subject: string;
  start: string;
  end: string;
  showAs: string;
  isRecurring: boolean;
  isMeeting: boolean;
  isAllDay: boolean;
  isCancelled: boolean;
  sensitivity: string;
  categories: string[];
}

export interface CreateEventInput {
  subject: string;
  /** ISO 8601 with offset (e.g. 2026-11-27T13:30:00-05:00). */
  start: string;
  end: string;
  /** Plain-text description. */
  body?: string;
  showAs?: 'Free' | 'Tentative' | 'Busy' | 'OOF';
  /** Reminder in minutes before start; 0 disables the reminder. */
  reminderMinutes?: number;
  /** Outlook categories (e.g. ["solo"]). */
  categories?: string[];
}

type OwaPayload = Record<string, unknown>;
type OwaCall = (action: string, payload: OwaPayload) => Promise<Record<string, any>>;

// ─────────────────────────────────────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────────────────────────────────────

function requestHeader(): OwaPayload {
  return {
    __type: 'JsonRequestHeaders:#Exchange',
    RequestServerVersion: 'V2018_01_08',
    TimeZoneContext: {
      __type: 'TimeZoneContext:#Exchange',
      TimeZoneDefinition: { __type: 'TimeZoneDefinitionType:#Exchange', Id: getTimeZone().windows },
    },
  };
}

/** Converts an ISO instant to wall-clock time in the configured zone ("YYYY-MM-DDTHH:mm:ss.000"). */
export function toWallClock(iso: string): string | null {
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return null;
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: getTimeZone().iana,
    year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23',
  }).formatToParts(d);
  const get = (t: string) => parts.find(p => p.type === t)?.value ?? '00';
  return `${get('year')}-${get('month')}-${get('day')}T${get('hour')}:${get('minute')}:${get('second')}.000`;
}

function hasOffset(iso: string): boolean {
  return /(Z|[+-]\d{2}:?\d{2})$/.test(iso);
}

function escapeHtml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
}

/**
 * Opens Outlook Web headless, captures the Bearer token, runs `fn` with an OWA caller.
 * One browser launch per tool call; the persistent profile allows only one user at a time.
 */
async function withOwa<T>(fn: (call: OwaCall) => Promise<Result<T>>): Promise<Result<T>> {
  let manager;
  try {
    manager = await createBrowserContext({ headless: true });
  } catch (e) {
    return err(createError(ErrorCode.BROWSER_ERROR, e instanceof Error ? e.message : String(e)));
  }

  try {
    const page: Page = manager.page;
    let authHeader: string | undefined;
    let mailbox: string | undefined;
    page.on('request', req => {
      if (req.url().includes('/owa/service.svc')) {
        const h = req.headers();
        if (h['authorization']?.startsWith('Bearer')) {
          authHeader = h['authorization'];
          mailbox = h['x-anchormailbox'];
        }
      }
    });

    await page.goto(OUTLOOK_CALENDAR_URL, { waitUntil: 'domcontentloaded' });
    const deadline = Date.now() + TOKEN_WAIT_MS;
    while (!authHeader && Date.now() < deadline) {
      await page.waitForTimeout(500);
    }
    if (!authHeader) {
      return err(createError(
        ErrorCode.AUTH_REQUIRED,
        'Could not obtain an Outlook Web token (session expired or sign-in required).',
        { suggestions: ['Call teams_login to authenticate, then retry'] }
      ));
    }

    const call: OwaCall = (action, payload) => page.evaluate(
      async ([a, auth, mbx, p]) => {
        const headers: Record<string, string> = {
          authorization: auth as string,
          action: a as string,
          'content-type': 'application/json; charset=utf-8',
          'x-owa-urlpostdata': encodeURIComponent(JSON.stringify(p)),
        };
        if (mbx) headers['x-anchormailbox'] = mbx as string;
        const r = await fetch(`/owa/service.svc?action=${a}&app=Calendar`, { method: 'POST', headers });
        if (!r.ok) throw new Error(`OWA ${a} failed: HTTP ${r.status}`);
        return r.json();
      },
      [action, authHeader, mailbox ?? '', payload] as const
    );

    return await fn(call);
  } catch (e) {
    log.error('outlook', `OWA call failed: ${e instanceof Error ? e.message : String(e)}`);
    return err(createError(ErrorCode.API_ERROR, e instanceof Error ? e.message : String(e)));
  } finally {
    await closeBrowser(manager, false).catch(() => undefined);
  }
}

function responseItem(res: Record<string, any>): Record<string, any> | undefined {
  return res?.Body?.ResponseMessages?.Items?.[0];
}

// ─────────────────────────────────────────────────────────────────────────────
// API functions
// ─────────────────────────────────────────────────────────────────────────────

/** Lists calendar events (including personal appointments and all-day events) in a range. */
export async function listCalendarEvents(startIso: string, endIso: string): Promise<Result<OutlookEvent[]>> {
  const start = hasOffset(startIso) ? toWallClock(startIso) : startIso;
  const end = hasOffset(endIso) ? toWallClock(endIso) : endIso;
  if (!start || !end) {
    return err(createError(ErrorCode.INVALID_INPUT, 'start and end must be ISO 8601 date-times.'));
  }

  return withOwa(async call => {
    const res = await call('GetCalendarView', {
      __type: 'GetCalendarViewJsonRequest:#Exchange',
      Header: requestHeader(),
      Body: {
        __type: 'GetCalendarViewRequest:#Exchange',
        CalendarId: {
          __type: 'TargetFolderId:#Exchange',
          BaseFolderId: { __type: 'DistinguishedFolderId:#Exchange', Id: 'calendar' },
        },
        RangeStart: start,
        RangeEnd: end,
        ClientSupportsIrm: true,
        OptimizeForRecurrence: true,
      },
    });
    const items: Array<Record<string, any>> = res?.Body?.Items ?? [];
    return ok(items.map(i => ({
      id: i.ItemId?.Id ?? '',
      changeKey: i.ItemId?.ChangeKey ?? '',
      subject: i.Subject ?? '',
      start: i.Start,
      end: i.End,
      showAs: i.FreeBusyType ?? 'Unknown',
      isRecurring: i.IsRecurring === true,
      isMeeting: i.IsMeeting === true,
      isAllDay: i.IsAllDayEvent === true,
      isCancelled: i.IsCancelled === true,
      sensitivity: i.Sensitivity ?? 'Normal',
      categories: i.Categories ?? [],
    })));
  });
}

/** Creates a personal calendar event (no attendees, no invitations sent). */
export async function createCalendarEvent(input: CreateEventInput): Promise<Result<OutlookEvent>> {
  if (!hasOffset(input.start) || !hasOffset(input.end)) {
    return err(createError(ErrorCode.INVALID_INPUT, 'start and end must include a UTC offset (e.g. 2026-11-27T13:30:00-05:00).'));
  }
  const start = toWallClock(input.start);
  const end = toWallClock(input.end);
  if (!start || !end) {
    return err(createError(ErrorCode.INVALID_INPUT, 'start and end must be valid ISO 8601 date-times.'));
  }
  if (new Date(input.end).getTime() <= new Date(input.start).getTime()) {
    return err(createError(ErrorCode.INVALID_INPUT, 'end must be after start.'));
  }

  const tz = getTimeZone().windows;
  const reminder = input.reminderMinutes ?? 15;

  return withOwa(async call => {
    const res = await call('CreateCalendarEvent', {
      __type: 'CreateItemJsonRequest:#Exchange',
      Header: requestHeader(),
      Body: {
        __type: 'CreateItemRequest:#Exchange',
        SavedItemFolderId: {
          __type: 'TargetFolderId:#Exchange',
          BaseFolderId: { __type: 'DistinguishedFolderId:#Exchange', Id: 'calendar' },
        },
        ItemShape: { __type: 'ItemResponseShape:#Exchange', BaseShape: 'IdOnly' },
        SendMeetingInvitations: 'SendToNone',
        Items: [{
          __type: 'CalendarItem:#Exchange',
          Subject: input.subject,
          Body: { BodyType: 'HTML', Value: escapeHtml(input.body ?? '') },
          Start: start,
          End: end,
          StartTimeZoneId: tz,
          EndTimeZoneId: tz,
          FreeBusyType: input.showAs ?? 'Busy',
          IsAllDayEvent: false,
          Sensitivity: 'Normal',
          ReminderIsSet: reminder > 0,
          ReminderMinutesBeforeStart: reminder,
          IsResponseRequested: true,
          Categories: input.categories ?? [],
          ClientSeriesId: `localevent:${crypto.randomUUID()}`,
        }],
      },
    });
    const msg = responseItem(res);
    const item = msg?.Items?.[0];
    if (msg?.ResponseCode !== 'NoError' || !item) {
      return err(createError(ErrorCode.API_ERROR, `Event creation failed: ${msg?.ResponseCode ?? 'no response'} ${msg?.MessageText ?? ''}`.trim()));
    }
    return ok({
      id: item.ItemId.Id,
      changeKey: item.ItemId.ChangeKey,
      subject: input.subject,
      start: input.start,
      end: input.end,
      showAs: input.showAs ?? 'Busy',
      isRecurring: false,
      isMeeting: false,
      isAllDay: false,
      isCancelled: false,
      sensitivity: 'Normal',
      categories: input.categories ?? [],
    });
  });
}

/** Deletes one event by its exact id (moved to Deleted Items). No pattern matching by design. */
export async function deleteCalendarEvent(id: string, changeKey?: string): Promise<Result<{ deleted: true }>> {
  return withOwa(async call => {
    const res = await call('DeleteItem', {
      __type: 'DeleteItemJsonRequest:#Exchange',
      Header: requestHeader(),
      Body: {
        __type: 'DeleteItemRequest:#Exchange',
        ItemIds: [{ __type: 'ItemId:#Exchange', Id: id, ...(changeKey ? { ChangeKey: changeKey } : {}) }],
        DeleteType: 'MoveToDeletedItems',
        SendMeetingCancellations: 'SendToNone',
      },
    });
    const msg = responseItem(res);
    if (msg?.ResponseCode !== 'NoError') {
      return err(createError(ErrorCode.API_ERROR, `Event deletion failed: ${msg?.ResponseCode ?? 'no response'}`));
    }
    return ok({ deleted: true as const });
  });
}
