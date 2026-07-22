import type { FaultInjectionRule } from "./errors.js";
export type GraphUser = {
  id: string;
  displayName: string;
  givenName?: string;
  surname?: string;
  mail: string;
  userPrincipalName: string;
  jobTitle?: string;
};

export type GraphMessage = {
  id: string;
  subject: string;
  bodyPreview: string;
  from: {
    emailAddress: {
      name: string;
      address: string;
    };
  };
  receivedDateTime: string;
  isRead: boolean;
};

export type MockGraphStore = {
  users: GraphUser[];
  messages: GraphMessage[];
  events: GraphCalendarEvent[];
  driveItems: GraphDriveItem[];
};

export type MockGraphClientOptions = {
  users?: GraphUser[];
  messages?: GraphMessage[];
  events?: GraphCalendarEvent[];
  driveItems?: GraphDriveItem[];
  meId?: string;
  /** Optional fault-injection rules applied before method handlers. */
  faults?: FaultInjectionRule[];
};

export type GraphCalendarEvent = {
  id: string;
  subject: string;
  bodyPreview?: string;
  start: { dateTime: string; timeZone: string };
  end: { dateTime: string; timeZone: string };
  location?: { displayName: string };
  organizer?: {
    emailAddress: {
      name: string;
      address: string;
    };
  };
  isAllDay?: boolean;
  isCancelled?: boolean;
};

export type GraphDriveItem = {
  id: string;
  name: string;
  size: number;
  webUrl?: string;
  createdDateTime: string;
  lastModifiedDateTime: string;
  folder?: { childCount: number };
  file?: { mimeType: string };
  parentReference?: {
    driveId: string;
    id: string;
    path: string;
  };
};
