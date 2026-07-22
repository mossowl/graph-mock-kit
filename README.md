# graph-mock-kit

Local mock Microsoft Graph client and fixtures for **offline** unit tests.

This package never talks to Microsoft 365 or the real Graph API. Use it to exercise Graph-shaped code paths in CI and local tests without credentials, network calls, or tenant access.

## Install

Requires **Node.js 18+**. From a clone of this repo:

```bash
npm install
npm run build
```

Import the package by path or after linking/publishing as `graph-mock-kit`.

## Usage

```ts
import { MockGraphClient, fixtures } from "graph-mock-kit";

const client = new MockGraphClient({
  users: fixtures.users,
  messages: fixtures.messages,
  events: fixtures.events,
  driveItems: fixtures.driveItems,
});

const me = await client.me.get();
const inbox = await client.me.messages.list();
const events = await client.me.calendar.events.list();
const files = await client.me.drive.items.list({ filesOnly: true });
```

### Calendar and OneDrive

```ts
const sprint = await client.me.calendar.events.get("evt-2001");
client.setEventCancelled("evt-2002", true);

const rootChildren = await client.me.drive.root.children.list();
const roadmap = await client.me.drive.items.get("drive-file-roadmap");
```

### Error simulation

Inject Graph-shaped failures (401 / 403 / 404 / 429 / 503) without hitting the network:

```ts
import { MockGraphClient, graphErrors, GraphError } from "graph-mock-kit";

const client = new MockGraphClient({
  faults: [
    {
      method: "me.messages.list",
      error: graphErrors.throttled(5),
      times: 1,
    },
  ],
});

try {
  await client.me.messages.list();
} catch (err) {
  if (err instanceof GraphError && err.status === 429) {
    // retry path under test
  }
}

client.injectFault({
  method: "users.get",
  error: graphErrors.forbidden(),
  times: 1,
});
```

## Scripts

| Script | Description |
| --- | --- |
| `npm run build` | Compile TypeScript to `dist/` |
| `npm run typecheck` | Typecheck without emitting |
| `npm test` | Run Vitest unit tests |

## What is mocked

- **Users** — stub directory entries (`id`, `displayName`, `mail`, …)
- **Messages** — stub mailbox items (`id`, `subject`, `from`, `bodyPreview`, …)
- **Calendar** — stub events (`id`, `subject`, `start`/`end`, `location`, …)
- **OneDrive** — stub drive items (folders + files with `mimeType`)
- **Errors** — `GraphError` with Graph-shaped JSON for fault injection
- **Client API** — `me.get()`, `users.*`, `me.messages.*`, `me.calendar.events.*`, `me.drive.*`

All data is in-memory fixtures. Reset between tests with `client.reset()`.

## Offline guarantee

- No HTTP client to `graph.microsoft.com`
- No MSAL / Azure AD login
- No environment secrets required for tests

## License

MIT — see [LICENSE](./LICENSE).
