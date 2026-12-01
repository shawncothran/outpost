# Decisions

## PWA Foundation

Use the existing repo's Vite, React, and TypeScript app foundation with `vite-plugin-pwa`. The JCHC Fest app informed the install affordance: defer the browser-native prompt until user intent, and show iOS-specific Add to Home Screen guidance. Keep the interface a web PWA for the pilot; add Capacitor only if app-store distribution becomes a real requirement.

Use Node.js 26 LTS for local tooling. The app builds a static mobile-first PWA. Supabase auth and storage code are implemented behind environment configuration, but no live project or production user data is configured.

## Local Spreadsheet Import

Provide a guided, paste-or-file import for Staff Roster, Patrol Roster, and Reference Data. Without Supabase configuration, imported data stays in the current browser and supports JSON backup/restore. With configured Google Auth and unit membership, the wizard saves to the authorized unit's RLS-protected workspace. Do not deploy real names until live access isolation, provider terms, deletion, and backups are verified.

## Managed Database and Authentication

Start with Supabase and PostgreSQL for the pilot, including managed authentication and Google sign-in. The pilot may use one deployment for multiple units, with unit data isolated and access managed manually.

The initial persistence adapter stores each unit's reusable roster and each outing in separate unit-scoped JSONB rows. This fits the small one-editor-per-outing pilot and lets concurrent work on different outing rows avoid clobbering. It is not a permanent normalized schema decision; migrate high-value relationships into tables if query/reporting needs justify it.

The free tier can pause an inactive project and require its owner to resume it; this is acceptable for the pilot. Independent backups and a tested recovery process remain required. Provider privacy terms, actual costs, and the backup approach must be reviewed before using real data.

See [hosting and data research](RESEARCH_HOSTING.md) for alternatives, sources, and unresolved limitations.
