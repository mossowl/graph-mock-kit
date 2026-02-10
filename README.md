# graph-mock-kit

Local mock Microsoft Graph client and fixtures for **offline** unit tests.

This package never talks to Microsoft 365 or the real Graph API. Use it to exercise Graph-shaped code paths in CI and local tests without credentials, network calls, or tenant access.

## Install

```bash
npm install
```

## Usage

```ts
import { MockGraphClient, fixtures } from "graph-mock-kit";

const client = new MockGraphClient({
  users: fixtures.users,
  messages: fixtures.messages,
});

const me = await client.me.get();
const inbox = await client.me.messages.list();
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
- **Client API** — `me.get()`, `users.get(id)`, `me.messages.list()`, and simple filtering helpers

All data is in-memory fixtures. Reset between tests with `client.reset()`.

## Offline guarantee

- No HTTP client to `graph.microsoft.com`
- No MSAL / Azure AD login
- No environment secrets required for tests

## License

MIT
