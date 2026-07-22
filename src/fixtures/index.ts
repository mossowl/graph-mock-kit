import type {
  GraphCalendarEvent,
  GraphDriveItem,
  GraphMessage,
  GraphUser,
} from "../types.js";

export const users: GraphUser[] = [
  {
    id: "user-alice",
    displayName: "Alice Nguyen",
    givenName: "Alice",
    surname: "Nguyen",
    mail: "alice@contoso.example",
    userPrincipalName: "alice@contoso.example",
    jobTitle: "Product Manager",
  },
  {
    id: "user-bob",
    displayName: "Bob Martinez",
    givenName: "Bob",
    surname: "Martinez",
    mail: "bob@contoso.example",
    userPrincipalName: "bob@contoso.example",
    jobTitle: "Engineer",
  },
  {
    id: "user-cara",
    displayName: "Cara Patel",
    givenName: "Cara",
    surname: "Patel",
    mail: "cara@contoso.example",
    userPrincipalName: "cara@contoso.example",
    jobTitle: "Designer",
  },
];

export const messages: GraphMessage[] = [
  {
    id: "msg-1001",
    subject: "Q2 planning notes",
    bodyPreview: "Sharing the offline planning outline for next week.",
    from: {
      emailAddress: {
        name: "Bob Martinez",
        address: "bob@contoso.example",
      },
    },
    receivedDateTime: "2026-03-12T09:15:00Z",
    isRead: false,
  },
  {
    id: "msg-1002",
    subject: "Design review follow-up",
    bodyPreview: "Action items from yesterday's mock Graph fixture review.",
    from: {
      emailAddress: {
        name: "Cara Patel",
        address: "cara@contoso.example",
      },
    },
    receivedDateTime: "2026-04-02T14:40:00Z",
    isRead: true,
  },
  {
    id: "msg-1003",
    subject: "Welcome to the team",
    bodyPreview: "Glad you are joining — here are the local test fixtures.",
    from: {
      emailAddress: {
        name: "Alice Nguyen",
        address: "alice@contoso.example",
      },
    },
    receivedDateTime: "2026-05-18T11:05:00Z",
    isRead: false,
  },
];

export const events: GraphCalendarEvent[] = [
  {
    id: "evt-2001",
    subject: "Sprint planning",
    bodyPreview: "Offline mock calendar event for planning.",
    start: { dateTime: "2026-07-22T15:00:00", timeZone: "UTC" },
    end: { dateTime: "2026-07-22T16:00:00", timeZone: "UTC" },
    location: { displayName: "Teams meeting" },
    organizer: {
      emailAddress: {
        name: "Alice Nguyen",
        address: "alice@contoso.example",
      },
    },
    isAllDay: false,
    isCancelled: false,
  },
  {
    id: "evt-2002",
    subject: "Design critique",
    bodyPreview: "Review mock Graph drive assets.",
    start: { dateTime: "2026-07-23T18:00:00", timeZone: "UTC" },
    end: { dateTime: "2026-07-23T19:00:00", timeZone: "UTC" },
    location: { displayName: "Conference Room B" },
    organizer: {
      emailAddress: {
        name: "Cara Patel",
        address: "cara@contoso.example",
      },
    },
    isAllDay: false,
    isCancelled: false,
  },
  {
    id: "evt-2003",
    subject: "Company holiday",
    start: { dateTime: "2026-08-01T00:00:00", timeZone: "UTC" },
    end: { dateTime: "2026-08-02T00:00:00", timeZone: "UTC" },
    isAllDay: true,
    isCancelled: false,
  },
];

export const driveItems: GraphDriveItem[] = [
  {
    id: "drive-root",
    name: "root",
    size: 0,
    createdDateTime: "2026-01-01T00:00:00Z",
    lastModifiedDateTime: "2026-01-01T00:00:00Z",
    folder: { childCount: 2 },
    parentReference: {
      driveId: "drive-me",
      id: "drive-root",
      path: "/drive/root:",
    },
  },
  {
    id: "drive-folder-specs",
    name: "Specs",
    size: 0,
    createdDateTime: "2026-02-10T10:00:00Z",
    lastModifiedDateTime: "2026-06-01T12:00:00Z",
    folder: { childCount: 1 },
    parentReference: {
      driveId: "drive-me",
      id: "drive-root",
      path: "/drive/root:",
    },
  },
  {
    id: "drive-file-roadmap",
    name: "Q3-roadmap.docx",
    size: 24576,
    webUrl: "https://contoso.example/drive/Q3-roadmap.docx",
    createdDateTime: "2026-03-05T09:30:00Z",
    lastModifiedDateTime: "2026-07-01T08:15:00Z",
    file: {
      mimeType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    },
    parentReference: {
      driveId: "drive-me",
      id: "drive-folder-specs",
      path: "/drive/root:/Specs",
    },
  },
  {
    id: "drive-file-budget",
    name: "budget.csv",
    size: 4096,
    webUrl: "https://contoso.example/drive/budget.csv",
    createdDateTime: "2026-04-12T14:00:00Z",
    lastModifiedDateTime: "2026-07-15T11:45:00Z",
    file: { mimeType: "text/csv" },
    parentReference: {
      driveId: "drive-me",
      id: "drive-root",
      path: "/drive/root:",
    },
  },
];
