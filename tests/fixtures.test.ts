import { describe, expect, it } from "vitest";
import { fixtures } from "../src/index.js";
import type {
  GraphCalendarEvent,
  GraphDriveItem,
  GraphMessage,
  GraphUser,
} from "../src/index.js";

function assertUser(user: GraphUser): void {
  expect(user.id.length).toBeGreaterThan(0);
  expect(user.displayName.length).toBeGreaterThan(0);
  expect(user.mail).toMatch(/@/);
  expect(user.userPrincipalName).toMatch(/@/);
}

function assertMessage(message: GraphMessage): void {
  expect(message.id.length).toBeGreaterThan(0);
  expect(message.subject.length).toBeGreaterThan(0);
  expect(message.from.emailAddress.address).toMatch(/@/);
  expect(message.receivedDateTime).toMatch(/^\d{4}-\d{2}-\d{2}T/);
}

function assertEvent(event: GraphCalendarEvent): void {
  expect(event.id.length).toBeGreaterThan(0);
  expect(event.subject.length).toBeGreaterThan(0);
  expect(event.start.dateTime.length).toBeGreaterThan(0);
  expect(event.end.dateTime.length).toBeGreaterThan(0);
  expect(event.start.timeZone.length).toBeGreaterThan(0);
  expect(event.end.timeZone.length).toBeGreaterThan(0);
}

function assertDriveItem(item: GraphDriveItem): void {
  expect(item.id.length).toBeGreaterThan(0);
  expect(item.name.length).toBeGreaterThan(0);
  expect(item.size).toBeGreaterThanOrEqual(0);
  expect(item.createdDateTime).toMatch(/^\d{4}-\d{2}-\d{2}T/);
  expect(item.lastModifiedDateTime).toMatch(/^\d{4}-\d{2}-\d{2}T/);
  // Exactly one of folder/file for non-empty semantics when present
  if (item.folder && item.file) {
    throw new Error(`Drive item ${item.id} cannot be both folder and file`);
  }
}

describe("fixtures shape contracts", () => {
  it("exports non-empty typed fixture collections", () => {
    expect(fixtures.users.length).toBeGreaterThanOrEqual(3);
    expect(fixtures.messages.length).toBeGreaterThanOrEqual(3);
    expect(fixtures.events.length).toBeGreaterThanOrEqual(3);
    expect(fixtures.driveItems.length).toBeGreaterThanOrEqual(3);
  });

  it("keeps unique ids across each fixture collection", () => {
    const uniq = (ids: string[]) => new Set(ids).size === ids.length;
    expect(uniq(fixtures.users.map((u) => u.id))).toBe(true);
    expect(uniq(fixtures.messages.map((m) => m.id))).toBe(true);
    expect(uniq(fixtures.events.map((e) => e.id))).toBe(true);
    expect(uniq(fixtures.driveItems.map((d) => d.id))).toBe(true);
  });

  it("validates users, messages, events, and drive items", () => {
    fixtures.users.forEach(assertUser);
    fixtures.messages.forEach(assertMessage);
    fixtures.events.forEach(assertEvent);
    fixtures.driveItems.forEach(assertDriveItem);
  });

  it("orders calendar event windows so end is not before start", () => {
    for (const event of fixtures.events) {
      expect(event.end.dateTime >= event.start.dateTime).toBe(true);
    }
  });

  it("includes at least one file and one folder in drive fixtures", () => {
    expect(fixtures.driveItems.some((d) => Boolean(d.file))).toBe(true);
    expect(fixtures.driveItems.some((d) => Boolean(d.folder))).toBe(true);
  });
});
