# Calendar Sync Service

A small Node.js service that puts Google Calendar and Microsoft Outlook / Teams calendars behind one REST API. Add your own OAuth credentials, connect a user once, and then create, read, update and delete events on either provider with the same request format.

A sample React client is available at [Google-calendar-client](https://github.com/umairahmed0777/Google-calendar-client).

## Features

- One API for both providers. Pass `provider: "google"` or `provider: "microsoft"` and the request body stays the same.
- OAuth 2.0 sign-in for Google and Microsoft.
- Tokens stored in PostgreSQL and refreshed automatically when they expire.
- Retries with exponential backoff on network errors, rate limits and 5xx responses.
- Database migrations that run automatically when the server starts.
- Easy to extend: each provider is a class behind a common interface, so a new provider is one new file plus one line in the factory.

## Tech stack

Node.js, Express, PostgreSQL, Sequelize, Google APIs client, Microsoft Graph client.

## Requirements

- Node.js 18 or later
- PostgreSQL 13 or later
- A Google Cloud OAuth client, a Microsoft Entra (Azure AD) app registration, or both

## Getting started

### 1. Clone and install

```bash
git clone https://github.com/umairahmed0777/Google-calendar-server.git
cd Google-calendar-server
npm install
```

### 2. Create the database

```bash
createdb calendar_db
```

### 3. Add your credentials

Create a file named `.env` in the project root:

```env
PORT=3000
NODE_ENV=development

# The URL of your front end. It is also used as the OAuth redirect URI.
FRONTEND_URL=http://localhost:5173

# PostgreSQL
DB_HOST=localhost
DB_PORT=5432
DB_NAME=calendar_db
DB_USER=postgres
DB_PASSWORD=

# Google (leave empty if you only use Microsoft)
GOOGLE_CLIENT_ID=
GOOGLE_CLIENT_SECRET=

# Microsoft (leave empty if you only use Google)
MICROSOFT_CLIENT_ID=
MICROSOFT_CLIENT_SECRET=
```

Where to get the keys:

- **Google:** in the [Google Cloud Console](https://console.cloud.google.com/), enable the Google Calendar API, create an OAuth client of type "Web application", and add your `FRONTEND_URL` as an authorised redirect URI.
- **Microsoft:** in the [Azure portal](https://portal.azure.com/), register an app, add your `FRONTEND_URL` as a web redirect URI, create a client secret, and grant the `Calendars.ReadWrite`, `User.Read` and `offline_access` permissions.

### 4. Run

```bash
npm run dev     # restarts on file changes
npm start       # production
```

The server starts on `http://localhost:3000` and runs any pending migrations first. Check it with `GET /api/health`.

## How sign-in works

1. Your front end calls `GET /api/auth/google` (or `/api/auth/microsoft`) and sends the user to the returned `authUrl`.
2. After the user approves, the provider redirects back to your `FRONTEND_URL` with a `code` in the query string.
3. Your front end posts that code to `POST /api/auth/google/callback` (or `/api/auth/microsoft/callback`).
4. The service exchanges the code for tokens, stores them, and returns the user with an `id`.
5. Send that `id` as `userId` on every calendar request.

## API

### Authentication

| Method | Path | Purpose |
|---|---|---|
| GET | `/api/auth/google` | Get the Google sign-in URL |
| POST | `/api/auth/google/callback` | Exchange a Google code for tokens. Body: `{ "code": "..." }` |
| GET | `/api/auth/microsoft` | Get the Microsoft sign-in URL |
| POST | `/api/auth/microsoft/callback` | Exchange a Microsoft code for tokens. Body: `{ "code": "..." }` |
| GET | `/api/auth/check?userId=...&provider=google` | Check whether a user has valid tokens |
| POST | `/api/auth/signout` | Remove a user's stored Google tokens. Body: `{ "userId": "..." }` |

Both callback routes also accept an optional `userId` to link the provider to an existing user.

### Calendar events

`provider` is optional and defaults to `google`. Accepted values are `google`, `microsoft`, `outlook` and `teams`.

| Method | Path | Purpose |
|---|---|---|
| POST | `/api/calendar/events` | Create an event |
| GET | `/api/calendar/events?userId=...` | List events. Optional: `provider`, `startDate`, `endDate`, `maxResults` |
| GET | `/api/calendar/events/:eventId?userId=...` | Get one event |
| PUT | `/api/calendar/events/:eventId` | Update an event |
| DELETE | `/api/calendar/events/:eventId` | Delete an event |

Create an event:

```bash
curl -X POST http://localhost:3000/api/calendar/events \
  -H "Content-Type: application/json" \
  -d '{
    "userId": "YOUR_USER_ID",
    "provider": "google",
    "title": "Project review",
    "description": "Monthly review",
    "location": "Online",
    "start": "2026-12-10T10:00:00Z",
    "end": "2026-12-10T11:00:00Z",
    "timeZone": "UTC",
    "attendees": ["someone@example.com"]
  }'
```

Required fields are `userId`, `title`, `start` and `end`, and `end` must be after `start`. Optional fields are `description`, `location`, `attendees`, `allDay`, `recurrence`, `reminders`, `color` and `timeZone`.

Every response has a `success` flag. Failures also include an `error` message and a `code`, for example:

```json
{
  "success": false,
  "error": "Validation failed",
  "code": "VALIDATION_ERROR",
  "details": ["Event title is required"]
}
```

## Project structure

```
src/
  index.js                 Express app and routes
  calendar/
    CalendarFactory.js     Picks the provider class
    base/                  Shared calendar and event interfaces
    providers/             GoogleCalendar.js, OutlookCalendar.js
  controllers/             Calendar controller
  services/TokenManager.js Token storage and refresh
  middleware/              Validation and error handling
  models/                  User and OAuthToken (Sequelize)
  migrations/              Database migrations
  utils/retry.js           Retry with exponential backoff
```

## Database migrations

Migrations run on start-up. To run them by hand:

```bash
npm run migrate            # apply pending migrations
npm run migrate:rollback   # undo the last one
```

## Known limitations

This service is meant to run behind your own back end. Before using it in production, be aware of the following:

- **The API has no authentication of its own.** It trusts the `userId` in each request, so do not expose it directly to the public internet.
- **Tokens are stored in the database without encryption.** Encrypt them at rest or restrict database access.
- **The Microsoft sign-in uses a fixed `state` value.** Replace it with a random value per request to protect against CSRF.
- **There are no automated tests yet.**

## Contributing

Issues and pull requests are welcome. For a new calendar provider, add a class in `src/calendar/providers/` that extends the base calendar and register it in `CalendarFactory.js`.

## License

[MIT](LICENSE)
