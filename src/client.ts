import {
  driveItems as defaultDriveItems,
  events as defaultEvents,
  messages as defaultMessages,
  users as defaultUsers,
} from "./fixtures/index.js";
import { GraphError, graphErrors, type FaultInjectionRule } from "./errors.js";
import type {
  GraphCalendarEvent,
  GraphDriveItem,
  GraphMessage,
  GraphUser,
  MockGraphClientOptions,
  MockGraphStore,
} from "./types.js";

function cloneEvent(event: GraphCalendarEvent): GraphCalendarEvent {
  const cloned: GraphCalendarEvent = {
    id: event.id,
    subject: event.subject,
    start: { ...event.start },
    end: { ...event.end },
  };
  if (event.bodyPreview !== undefined) cloned.bodyPreview = event.bodyPreview;
  if (event.location) cloned.location = { ...event.location };
  if (event.organizer) {
    cloned.organizer = { emailAddress: { ...event.organizer.emailAddress } };
  }
  if (event.isAllDay !== undefined) cloned.isAllDay = event.isAllDay;
  if (event.isCancelled !== undefined) cloned.isCancelled = event.isCancelled;
  return cloned;
}

function cloneDriveItem(item: GraphDriveItem): GraphDriveItem {
  const cloned: GraphDriveItem = {
    id: item.id,
    name: item.name,
    size: item.size,
    createdDateTime: item.createdDateTime,
    lastModifiedDateTime: item.lastModifiedDateTime,
  };
  if (item.webUrl !== undefined) cloned.webUrl = item.webUrl;
  if (item.folder) cloned.folder = { ...item.folder };
  if (item.file) cloned.file = { ...item.file };
  if (item.parentReference) cloned.parentReference = { ...item.parentReference };
  return cloned;
}

function cloneStore(store: MockGraphStore): MockGraphStore {
  return {
    users: store.users.map((u) => ({ ...u })),
    messages: store.messages.map((m) => ({
      ...m,
      from: {
        emailAddress: { ...m.from.emailAddress },
      },
    })),
    events: store.events.map(cloneEvent),
    driveItems: store.driveItems.map(cloneDriveItem),
  };
}

/**
 * In-memory Microsoft Graph mock. Offline only — never calls the network.
 */
export class MockGraphClient {
  private initial: MockGraphStore;
  private store: MockGraphStore;
  private meId: string;
  private faults: Map<string, { error: GraphError; remaining: number }>;

  readonly me: {
    get: () => Promise<GraphUser>;
    messages: {
      list: (options?: { unreadOnly?: boolean }) => Promise<GraphMessage[]>;
      get: (id: string) => Promise<GraphMessage>;
    };
    calendar: {
      events: {
        list: (options?: {
          includeCancelled?: boolean;
        }) => Promise<GraphCalendarEvent[]>;
        get: (id: string) => Promise<GraphCalendarEvent>;
      };
    };
    drive: {
      root: {
        children: {
          list: () => Promise<GraphDriveItem[]>;
        };
      };
      items: {
        get: (id: string) => Promise<GraphDriveItem>;
        list: (options?: { filesOnly?: boolean }) => Promise<GraphDriveItem[]>;
      };
    };
  };

  readonly users: {
    list: () => Promise<GraphUser[]>;
    get: (id: string) => Promise<GraphUser>;
  };

  constructor(options: MockGraphClientOptions = {}) {
    this.initial = {
      users: options.users ? options.users.map((u) => ({ ...u })) : [...defaultUsers],
      messages: options.messages
        ? options.messages.map((m) => ({
            ...m,
            from: { emailAddress: { ...m.from.emailAddress } },
          }))
        : [...defaultMessages],
      events: options.events
        ? options.events.map(cloneEvent)
        : defaultEvents.map(cloneEvent),
      driveItems: options.driveItems
        ? options.driveItems.map(cloneDriveItem)
        : defaultDriveItems.map(cloneDriveItem),
    };
    this.store = cloneStore(this.initial);
    this.meId = options.meId ?? this.store.users[0]?.id ?? "user-alice";
    this.faults = new Map();
    for (const rule of options.faults ?? []) {
      this.injectFault(rule);
    }

    this.me = {
      get: async () => {
        this.maybeThrow("me.get");
        return this.requireUser(this.meId);
      },
      messages: {
        list: async (listOptions) => {
          this.maybeThrow("me.messages.list");
          const items = [...this.store.messages].sort((a, b) =>
            a.receivedDateTime < b.receivedDateTime ? 1 : -1,
          );
          if (listOptions?.unreadOnly) {
            return items.filter((m) => !m.isRead);
          }
          return items;
        },
        get: async (id) => {
          this.maybeThrow("me.messages.get");
          return this.requireMessage(id);
        },
      },
      calendar: {
        events: {
          list: async (listOptions) => {
            this.maybeThrow("me.calendar.events.list");
            const items = this.store.events.map(cloneEvent).sort((a, b) =>
              a.start.dateTime < b.start.dateTime ? -1 : 1,
            );
            if (listOptions?.includeCancelled) {
              return items;
            }
            return items.filter((e) => !e.isCancelled);
          },
          get: async (id) => {
            this.maybeThrow("me.calendar.events.get");
            return this.requireEvent(id);
          },
        },
      },
      drive: {
        root: {
          children: {
            list: async () => {
              this.maybeThrow("me.drive.root.children.list");
              return this.store.driveItems
                .filter(
                  (item) =>
                    item.id !== "drive-root" &&
                    item.parentReference?.id === "drive-root",
                )
                .map(cloneDriveItem);
            },
          },
        },
        items: {
          get: async (id) => {
            this.maybeThrow("me.drive.items.get");
            return this.requireDriveItem(id);
          },
          list: async (listOptions) => {
            this.maybeThrow("me.drive.items.list");
            const items = this.store.driveItems.map(cloneDriveItem);
            if (listOptions?.filesOnly) {
              return items.filter((item) => Boolean(item.file));
            }
            return items;
          },
        },
      },
    };

    this.users = {
      list: async () => {
        this.maybeThrow("users.list");
        return [...this.store.users];
      },
      get: async (id) => {
        this.maybeThrow("users.get");
        return this.requireUser(id);
      },
    };
  }

  /** Restore the original fixture snapshot. */
  reset(): void {
    this.store = cloneStore(this.initial);
  }

  /** Replace messages in the live store (useful for targeted tests). */
  seedMessages(messages: GraphMessage[]): void {
    this.store.messages = messages.map((m) => ({
      ...m,
      from: { emailAddress: { ...m.from.emailAddress } },
    }));
  }

  /** Replace calendar events in the live store. */
  seedEvents(events: GraphCalendarEvent[]): void {
    this.store.events = events.map(cloneEvent);
  }

  /** Replace drive items in the live store. */
  seedDriveItems(items: GraphDriveItem[]): void {
    this.store.driveItems = items.map(cloneDriveItem);
  }

  /** Mark a message read/unread without touching a real mailbox. */
  setMessageRead(id: string, isRead: boolean): void {
    const message = this.store.messages.find((m) => m.id === id);
    if (!message) {
      throw graphErrors.notFound(`messages/${id}`);
    }
    message.isRead = isRead;
  }

  /** Cancel or restore a calendar event in the live store. */
  setEventCancelled(id: string, isCancelled: boolean): void {
    const event = this.store.events.find((e) => e.id === id);
    if (!event) {
      throw graphErrors.notFound(`events/${id}`);
    }
    event.isCancelled = isCancelled;
  }


  /** Queue a Graph-shaped fault for a method key (e.g. `users.get`). */
  injectFault(rule: FaultInjectionRule): void {
    this.faults.set(rule.method, {
      error: rule.error,
      remaining: rule.times ?? Number.POSITIVE_INFINITY,
    });
  }

  /** Remove all queued faults. */
  clearFaults(): void {
    this.faults.clear();
  }

  private maybeThrow(method: string): void {
    const fault = this.faults.get(method);
    if (!fault) return;
    fault.remaining -= 1;
    if (fault.remaining <= 0) {
      this.faults.delete(method);
    }
    throw fault.error;
  }

  private requireUser(id: string): GraphUser {
    const user = this.store.users.find((u) => u.id === id);
    if (!user) {
      throw graphErrors.notFound(`users/${id}`);
    }
    return { ...user };
  }

  private requireMessage(id: string): GraphMessage {
    const message = this.store.messages.find((m) => m.id === id);
    if (!message) {
      throw graphErrors.notFound(`messages/${id}`);
    }
    return {
      ...message,
      from: { emailAddress: { ...message.from.emailAddress } },
    };
  }

  private requireEvent(id: string): GraphCalendarEvent {
    const event = this.store.events.find((e) => e.id === id);
    if (!event) {
      throw graphErrors.notFound(`events/${id}`);
    }
    return cloneEvent(event);
  }

  private requireDriveItem(id: string): GraphDriveItem {
    const item = this.store.driveItems.find((d) => d.id === id);
    if (!item) {
      throw graphErrors.notFound(`drive/items/${id}`);
    }
    return cloneDriveItem(item);
  }
}
