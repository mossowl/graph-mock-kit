import type { GraphMessage, GraphUser } from "../types.js";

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
