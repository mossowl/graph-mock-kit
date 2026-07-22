import { describe, expect, it } from "vitest";
import { MockGraphClient, fixtures } from "../src/index.js";

describe("MockGraphClient", () => {
  it("returns the default me user from fixtures", async () => {
    const client = new MockGraphClient();
    const me = await client.me.get();
    expect(me.id).toBe(fixtures.users[0]?.id);
    expect(me.mail).toContain("@contoso.example");
  });

  it("lists users offline without network", async () => {
    const client = new MockGraphClient();
    const users = await client.users.list();
    expect(users).toHaveLength(fixtures.users.length);
    expect(users.map((u) => u.id)).toEqual(fixtures.users.map((u) => u.id));
  });

  it("gets a user by id or throws", async () => {
    const client = new MockGraphClient();
    const bob = await client.users.get("user-bob");
    expect(bob.displayName).toBe("Bob Martinez");
    await expect(client.users.get("missing")).rejects.toThrow(/User not found/);
  });

  it("lists messages newest first and supports unreadOnly", async () => {
    const client = new MockGraphClient();
    const all = await client.me.messages.list();
    expect(all[0]?.id).toBe("msg-1003");

    const unread = await client.me.messages.list({ unreadOnly: true });
    expect(unread.every((m) => !m.isRead)).toBe(true);
    expect(unread).toHaveLength(2);
  });

  it("gets a message by id", async () => {
    const client = new MockGraphClient();
    const message = await client.me.messages.get("msg-1001");
    expect(message.subject).toBe("Q2 planning notes");
  });

  it("resets mutated state to the original fixtures", async () => {
    const client = new MockGraphClient();
    client.setMessageRead("msg-1001", true);
    expect((await client.me.messages.get("msg-1001")).isRead).toBe(true);

    client.reset();
    expect((await client.me.messages.get("msg-1001")).isRead).toBe(false);
  });

  it("accepts custom seeded fixtures", async () => {
    const client = new MockGraphClient({
      meId: "user-cara",
      users: [
        {
          id: "user-cara",
          displayName: "Cara Patel",
          mail: "cara@contoso.example",
          userPrincipalName: "cara@contoso.example",
        },
      ],
      messages: [],
    });

    expect((await client.me.get()).id).toBe("user-cara");
    expect(await client.me.messages.list()).toEqual([]);
  });
});

describe("MockGraphClient calendar and drive", () => {
  it("lists calendar events chronologically and skips cancelled by default", async () => {
    const client = new MockGraphClient();
    const events = await client.me.calendar.events.list();
    expect(events.map((e) => e.id)).toEqual(["evt-2001", "evt-2002", "evt-2003"]);

    client.setEventCancelled("evt-2002", true);
    const active = await client.me.calendar.events.list();
    expect(active.map((e) => e.id)).toEqual(["evt-2001", "evt-2003"]);

    const all = await client.me.calendar.events.list({ includeCancelled: true });
    expect(all).toHaveLength(3);
  });

  it("gets a calendar event by id or throws", async () => {
    const client = new MockGraphClient();
    const event = await client.me.calendar.events.get("evt-2001");
    expect(event.subject).toBe("Sprint planning");
    await expect(client.me.calendar.events.get("missing")).rejects.toThrow(
      /Event not found/,
    );
  });

  it("lists drive root children and files-only items", async () => {
    const client = new MockGraphClient();
    const children = await client.me.drive.root.children.list();
    expect(children.map((c) => c.id).sort()).toEqual([
      "drive-file-budget",
      "drive-folder-specs",
    ]);

    const files = await client.me.drive.items.list({ filesOnly: true });
    expect(files.every((f) => Boolean(f.file))).toBe(true);
    expect(files).toHaveLength(2);
  });

  it("gets a drive item by id", async () => {
    const client = new MockGraphClient();
    const item = await client.me.drive.items.get("drive-file-roadmap");
    expect(item.name).toBe("Q3-roadmap.docx");
    expect(item.file?.mimeType).toContain("wordprocessingml");
  });
});
