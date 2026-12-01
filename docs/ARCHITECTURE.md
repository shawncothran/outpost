# Architecture

## Current foundation

- One static Vite application using React and TypeScript.
- `vite-plugin-pwa` generates the manifest, static precache service worker, and web install registration. Only application assets are cached; roster data is not cached by the service worker.
- Without Supabase environment variables, local storage persists a synthetic workspace or an explicitly imported spreadsheet snapshot in the current browser.
- With both Supabase variables configured, Google Auth and unit membership gate the app; the reusable roster and each outing are saved to separate unit-scoped rows under RLS.
- Node.js 26 LTS is the local runtime target.

The PWA is installable and the planning workflow runs locally. Auth, RLS SQL, and remote persistence code exist, but no live Supabase project has been configured or verified. The product is not yet cleared for real-data production use: provider privacy terms, live cross-unit denial, durable independent backup, and a restore drill remain outstanding.

## Target service boundary

Use Supabase Auth for Google sign-in and PostgreSQL as the system of record. The starter schema stores reusable unit roster data and each outing plan in separate JSONB rows keyed by unit; this keeps different outings independently writable for the one-editor-per-outing pilot. Normalize individual tables when multi-editor behavior, reporting, or database constraints require it. Each row has a unit boundary. Enable Row Level Security on exposed tables and authorize all reads, writes, deletes, and exports from the signed-in user's unit membership. Never rely on client-side filtering as authorization.

The first application slice should use one application deployment for several manually onboarded units. An owner-managed authorization list is acceptable during the pilot; no invitations or in-app access-administration screen are needed yet.

## Data and privacy

- Keep only names, unit membership, camp membership, meal attendance, family links, and planning assignments needed by the workflow.
- Do not collect dates of birth, addresses, health records, emergency contacts, or private messages.
- In local mode, imported roster data stays in browser storage and can be exported as a local JSON backup. It is not uploaded or embedded in source.
- In configured mode, only a signed-in user with membership can import/save to that unit's remote workspace; this path still needs live RLS verification before real-data deployment.
- Do not put roster data in static assets, logs, service-worker caches, public exports, or repository fixtures.
- Deleting a person must remove identifying information from live historical plans while retaining unresolved assignments as unassigned. Define how backups and restores honor deletion before production use.
- Printable plans are user-selected exports; app privacy and export distribution are different controls.

## Hosting and recovery

Deploy the static PWA to managed static hosting. Supabase Free is an acceptable pilot starting point despite inactivity pauses; verify current limits and actual spend. Production use requires an independent export/backup path, restricted backup access, a documented recovery point/time, and a successful restore drill. A printable outing plan is not a database backup.

## Mobile distribution

The PWA is the MVP. Capacitor can wrap the existing web app for iOS/Android later; app-store signing, native auth behavior, device testing, and review remain separate work. Do not add a native project until distribution is required.

## Deploy

`netlify.toml` builds and publishes the static `dist/` PWA. Set `VITE_SUPABASE_URL` and `VITE_SUPABASE_ANON_KEY` as deployment environment variables only after the Supabase project, Google OAuth provider, migration, membership policies, and restore procedure are configured. The anon/publishable key is public; never configure a service-role key in the browser build.