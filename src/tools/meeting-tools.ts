/**
 * Meeting/calendar-related tool handlers.
 */

import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolContext, ToolResult } from './index.js';
import { handleApiResult } from './index.js';
import { getCalendarView } from '../api/calendar-api.js';
import { getTranscriptContent } from '../api/transcript-api.js';
import { listCalendarEvents, createCalendarEvent, deleteCalendarEvent } from '../api/outlook-calendar-api.js';
import {
  DEFAULT_MEETING_LIMIT,
  MAX_MEETING_LIMIT,
} from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Schemas
// ─────────────────────────────────────────────────────────────────────────────

export const GetMeetingsInputSchema = z.object({
  startDate: z.string().optional(),
  endDate: z.string().optional(),
  limit: z.number().min(1).max(MAX_MEETING_LIMIT).optional().default(DEFAULT_MEETING_LIMIT),
});

export const GetTranscriptInputSchema = z.object({
  threadId: z.string().min(1),
  meetingDate: z.string().optional(),
});

// ─────────────────────────────────────────────────────────────────────────────
// Tool Definitions
// ─────────────────────────────────────────────────────────────────────────────

const getMeetingsToolDefinition: Tool = {
  name: 'teams_get_meetings',
  description: 'Get meetings from your Teams calendar. Returns meetings with: subject, startTime, endTime, organizer (name/email), location, joinUrl (Teams link), threadId (use with teams_get_thread to read meeting chat), myResponse (None/Accepted/Tentative/Declined), showAs (Free/Busy), isOrganizer. Defaults to next 7 days from now. For past meetings (e.g., "summarise my last meeting"), set startDate to a past date. To find meetings with a person, get results and filter by organizer.email.',
  inputSchema: {
    type: 'object',
    properties: {
      startDate: {
        type: 'string',
        description: 'Start of date range (ISO 8601, e.g., "2026-02-01T00:00:00.000Z"). Defaults to now.',
      },
      endDate: {
        type: 'string',
        description: 'End of date range (ISO 8601). Defaults to 7 days from now.',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of meetings to return (default: 50, max: 200)',
      },
    },
    required: [],
  },
};

// ─────────────────────────────────────────────────────────────────────────────
// Handlers
// ─────────────────────────────────────────────────────────────────────────────

async function handleGetMeetings(
  input: z.infer<typeof GetMeetingsInputSchema>,
  _ctx: ToolContext
): Promise<ToolResult> {
  const result = await getCalendarView({
    startDate: input.startDate,
    endDate: input.endDate,
    limit: input.limit,
  });

  return handleApiResult(result, (value) => ({
    count: value.count,
    meetings: value.meetings,
  }));
}

// ─────────────────────────────────────────────────────────────────────────────
// Transcript Tool
// ─────────────────────────────────────────────────────────────────────────────

const getTranscriptToolDefinition: Tool = {
  name: 'teams_get_transcript',
  description: 'Get the transcript of a Teams meeting. Requires the meeting\'s threadId (from teams_get_meetings). Returns formatted transcript text with timestamps and speaker names, ready for reading or summarization. The meeting must have had transcription enabled. Optionally pass meetingDate (ISO string, e.g. the startTime from teams_get_meetings) to narrow the search.',
  inputSchema: {
    type: 'object',
    properties: {
      threadId: {
        type: 'string',
        description: 'The meeting thread ID (from the threadId field of teams_get_meetings results, e.g., "19:meeting_xxx@thread.v2").',
      },
      meetingDate: {
        type: 'string',
        description: 'Optional ISO date/time of the meeting (e.g., the startTime from teams_get_meetings). Helps narrow the search for recurring meetings.',
      },
    },
    required: ['threadId'],
  },
};

async function handleGetTranscript(
  input: z.infer<typeof GetTranscriptInputSchema>,
  _ctx: ToolContext
): Promise<ToolResult> {
  const result = await getTranscriptContent(input.threadId, input.meetingDate);

  return handleApiResult(result, (value) => ({
    meetingTitle: value.meetingTitle,
    speakers: value.speakers,
    entryCount: value.entryCount,
    transcript: value.formattedText,
  }));
}

// ─────────────────────────────────────────────────────────────────────────────
// Exports
// ─────────────────────────────────────────────────────────────────────────────

export const getMeetingsTool: RegisteredTool<typeof GetMeetingsInputSchema> = {
  definition: getMeetingsToolDefinition,
  schema: GetMeetingsInputSchema,
  handler: handleGetMeetings,
};

export const getTranscriptTool: RegisteredTool<typeof GetTranscriptInputSchema> = {
  definition: getTranscriptToolDefinition,
  schema: GetTranscriptInputSchema,
  handler: handleGetTranscript,
};


// ─────────────────────────────────────────────────────────────────────────────
// Outlook calendar tools (Outlook Web API: full calendar, create, delete)
// ─────────────────────────────────────────────────────────────────────────────

export const ListCalendarEventsInputSchema = z.object({
  start: z.string().min(1),
  end: z.string().min(1),
});

export const CreateEventInputSchema = z.object({
  subject: z.string().min(1).max(255),
  start: z.string().min(1),
  end: z.string().min(1),
  body: z.string().max(10000).optional(),
  showAs: z.enum(['Free', 'Tentative', 'Busy', 'OOF']).optional(),
  reminderMinutes: z.number().int().min(0).max(10080).optional(),
  categories: z.array(z.string().min(1).max(100)).max(10).optional(),
});

export const DeleteEventInputSchema = z.object({
  id: z.string().min(1),
  changeKey: z.string().optional(),
});

const listCalendarEventsToolDefinition: Tool = {
  name: 'teams_list_calendar_events',
  description: 'List ALL events of the Outlook calendar in a date range, including personal appointments, blocks and all-day events that teams_get_meetings hides. Returns id and changeKey (for teams_delete_event), subject, start, end, showAs, recurrence, sensitivity and categories. Uses Outlook Web in a headless browser (about 10-20 seconds per call).',
  inputSchema: {
    type: 'object',
    properties: {
      start: { type: 'string', description: 'Start of range (ISO 8601; with an offset such as -05:00, or local wall-clock time without offset).' },
      end: { type: 'string', description: 'End of range (ISO 8601).' },
    },
    required: ['start', 'end'],
  },
};

const createEventToolDefinition: Tool = {
  name: 'teams_create_event',
  description: 'Create a personal event (for example a work block) in the user\'s Outlook calendar. No attendees and no invitations are sent. Times must include a UTC offset. Show the user the exact subject, start, end and showAs and get explicit approval before calling. Uses Outlook Web in a headless browser (about 10-20 seconds per call). Returns id and changeKey, which teams_delete_event needs to undo the creation.',
  inputSchema: {
    type: 'object',
    properties: {
      subject: { type: 'string', description: 'Event title.' },
      start: { type: 'string', description: 'Start, ISO 8601 with offset (e.g. 2026-11-27T13:30:00-05:00).' },
      end: { type: 'string', description: 'End, ISO 8601 with offset. Must be after start.' },
      body: { type: 'string', description: 'Optional plain-text description.' },
      showAs: { type: 'string', enum: ['Free', 'Tentative', 'Busy', 'OOF'], description: 'Availability shown to others (default Busy).' },
      reminderMinutes: { type: 'number', description: 'Reminder in minutes before start (default 15, 0 disables).' },
      categories: { type: 'array', items: { type: 'string' }, description: 'Outlook categories to apply (e.g. ["solo"]). Names need not exist in the user\'s category list.' },
    },
    required: ['subject', 'start', 'end'],
  },
};

const deleteEventToolDefinition: Tool = {
  name: 'teams_delete_event',
  description: 'Delete ONE calendar event by its exact id (from teams_create_event or teams_list_calendar_events). The event goes to Deleted Items. There is no pattern matching: confirm with the user which event (subject, time) will be deleted before calling. Cancellations are never sent to attendees.',
  inputSchema: {
    type: 'object',
    properties: {
      id: { type: 'string', description: 'Event id.' },
      changeKey: { type: 'string', description: 'Optional change key returned with the id.' },
    },
    required: ['id'],
  },
};

async function handleListCalendarEvents(
  input: z.infer<typeof ListCalendarEventsInputSchema>,
  _ctx: ToolContext
): Promise<ToolResult> {
  const result = await listCalendarEvents(input.start, input.end);
  return handleApiResult(result, (events) => ({ count: events.length, events }));
}

async function handleCreateEvent(
  input: z.infer<typeof CreateEventInputSchema>,
  _ctx: ToolContext
): Promise<ToolResult> {
  const result = await createCalendarEvent(input);
  return handleApiResult(result, (event) => ({ event }));
}

async function handleDeleteEvent(
  input: z.infer<typeof DeleteEventInputSchema>,
  _ctx: ToolContext
): Promise<ToolResult> {
  const result = await deleteCalendarEvent(input.id, input.changeKey);
  return handleApiResult(result, (value) => ({ ...value }));
}

export const listCalendarEventsTool: RegisteredTool<typeof ListCalendarEventsInputSchema> = {
  definition: listCalendarEventsToolDefinition,
  schema: ListCalendarEventsInputSchema,
  handler: handleListCalendarEvents,
};

export const createEventTool: RegisteredTool<typeof CreateEventInputSchema> = {
  definition: createEventToolDefinition,
  schema: CreateEventInputSchema,
  handler: handleCreateEvent,
};

export const deleteEventTool: RegisteredTool<typeof DeleteEventInputSchema> = {
  definition: deleteEventToolDefinition,
  schema: DeleteEventInputSchema,
  handler: handleDeleteEvent,
};

/** All meeting-related tools. */
export const meetingTools = [getMeetingsTool, getTranscriptTool, listCalendarEventsTool, createEventTool, deleteEventTool];
