import { messages as defaultMessages, users as defaultUsers } from "./fixtures/index.js";
import type {
  GraphMessage,
  GraphUser,
  MockGraphClientOptions,
  MockGraphStore,
} from "./types.js";

function cloneStore(store: MockGraphStore): MockGraphStore {
  return {
    users: store.users.map((u) => ({ ...u })),
    messages: store.messages.map((m) => ({
      ...m,
      from: {
        emailAddress: { ...m.from.emailAddress },
      },
    })),
  };
}

/**
 * In-memory Microsoft Graph mock. Offline only — never calls the network.
 */
export class MockGraphClient {
  private initial: MockGraphStore;
  private store: MockGraphStore;
  private meId: string;

  readonly me: {
    get: () => Promise<GraphUser>;
    messages: {
      list: (options?: { unreadOnly?: boolean }) => Promise<GraphMessage[]>;
      get: (id: string) => Promise<GraphMessage>;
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
    };
    this.store = cloneStore(this.initial);
    this.meId = options.meId ?? this.store.users[0]?.id ?? "user-alice";

    this.me = {
      get: async () => this.requireUser(this.meId),
      messages: {
        list: async (listOptions) => {
          const items = [...this.store.messages].sort((a, b) =>
            a.receivedDateTime < b.receivedDateTime ? 1 : -1,
          );
          if (listOptions?.unreadOnly) {
            return items.filter((m) => !m.isRead);
          }
          return items;
        },
        get: async (id) => this.requireMessage(id),
      },
    };

    this.users = {
      list: async () => [...this.store.users],
      get: async (id) => this.requireUser(id),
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

  /** Mark a message read/unread without touching a real mailbox. */
  setMessageRead(id: string, isRead: boolean): void {
    const message = this.store.messages.find((m) => m.id === id);
    if (!message) {
      throw new Error(`Message not found: ${id}`);
    }
    message.isRead = isRead;
  }

  private requireUser(id: string): GraphUser {
    const user = this.store.users.find((u) => u.id === id);
    if (!user) {
      throw new Error(`User not found: ${id}`);
    }
    return { ...user };
  }

  private requireMessage(id: string): GraphMessage {
    const message = this.store.messages.find((m) => m.id === id);
    if (!message) {
      throw new Error(`Message not found: ${id}`);
    }
    return {
      ...message,
      from: { emailAddress: { ...message.from.emailAddress } },
    };
  }
}
