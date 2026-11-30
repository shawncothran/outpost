# Decisions

## Managed Database and Authentication

Start with Supabase and PostgreSQL for the pilot, including managed authentication and Google sign-in. The pilot may use one deployment for multiple units, with unit data isolated and access managed manually.

The free tier can pause an inactive project and require its owner to resume it; this is acceptable for the pilot. Independent backups and a tested recovery process remain required. Provider privacy terms, actual costs, and the backup approach must be reviewed before using real data.

See [hosting and data research](RESEARCH_HOSTING.md) for alternatives, sources, and unresolved limitations.
