# BuyBack Operations Portal

A web portal for the Extension Department to register poultry batches, record catching results, verify records, and review operational reports and monthly KPIs.

## Features

- Batch registration and catching data entry
- Catching record verification
- Batch reports and breakdowns
- KPI dashboard with monthly summaries and metric breakdowns
- PostgreSQL or Google Sheets as the data store
- Username and password sign-in with configurable report-only access

## Tech stack

- Next.js 16 App Router and React 19
- TypeScript
- PostgreSQL (`pg`) or Google Apps Script connected to Google Sheets
- Tailwind CSS 4 and Turbopack

## Requirements

- Node.js 20.9 or newer
- npm
- Access to a configured PostgreSQL database or Google Sheets Apps Script deployment

## Run locally

1. Clone the repository and install dependencies:

   ```bash
   npm ci
   ```

2. Create `.env.local` in the project root. Add the required data store settings and login settings shown below.

3. Start the development server:

   ```bash
   npm run dev
   ```

4. Open [http://localhost:3000](http://localhost:3000).

The root route opens the login page. After signing in, the app opens the operations portal. You can also visit `/kpi` directly after signing in.

## Environment variables

`.env*` files are ignored by Git. Keep real passwords, API keys, and database credentials out of commits.

### Authentication

Configure up to three accounts. Leave an unused account's username and password blank.

```env
APP_USER_1=
APP_PASSWORD_1=
APP_USER_2=
APP_PASSWORD_2=
APP_USER_3=
APP_PASSWORD_3=
SESSION_SECRET=
APP_REPORT_ONLY_USERS=Sanjeewa
```

`SESSION_SECRET` must be at least 32 characters. `APP_REPORT_ONLY_USERS` is a comma-separated list of accounts that can view Reports and KPI but cannot enter or verify data; it defaults to `Sanjeewa` when omitted.

### Choose a data store

Set `DATA_STORE=google_sheets` to use the Google Sheets integration. Any other value uses PostgreSQL.

#### Google Sheets

```env
DATA_STORE=google_sheets
GOOGLE_APPS_SCRIPT_URL=https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec
GOOGLE_SHEETS_API_KEY=your-long-random-api-key
```

Follow the [Google Sheets setup guide](GOOGLE_SHEETS_SETUP_SI.md) to create the sheet, deploy the Apps Script, and configure the matching API key.

#### PostgreSQL

```env
DATA_STORE=postgres
PGHOST=localhost
PGPORT=5432
PGDATABASE=buyback
PGUSER=your_database_user
PGPASSWORD=your_database_password
```

Provide a PostgreSQL database with the schema expected by the app. Database migration files are in [`database/migrations`](database/migrations).

## Main routes

| Route | Purpose |
| --- | --- |
| `/login` | Sign in |
| `/entry` | Register batches |
| `/catching` | Enter catching results |
| `/verify-catching` | Review and verify catching records |
| `/reports` | Browse reports |
| `/kpi` | Monthly KPI dashboard |

## Useful commands

```bash
npm run dev    # Start the development server
npm run lint   # Run ESLint
npm run build  # Create a production build
npm run start  # Start the production server
```

## Deployment

Deploy as a Node.js Next.js application. Set the same environment variables in the hosting provider that you use locally, including the database or Google Sheets credentials and authentication settings. Do not commit `.env.local` or publish its secrets.
