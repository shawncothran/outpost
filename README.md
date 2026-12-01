# Outpost

Outpost is a mobile-first Scout outing planner built to help youth leaders coordinate camp plans. The current PWA prototype includes a synthetic Outpost 2027 plan, a patrol-menu backpacking example, a local spreadsheet import, assignment suggestions, and printable plans.

## Run Locally

Requires Node.js 26 LTS.

```bash
npm install
npm run dev
```

Run checks and create a production build:

```bash
npm test
npm run build
npm run preview
```

The PWA manifest, static service worker, and PNG app icons are generated during build. After editing `public/icons/outpost.svg`, regenerate platform icon sizes with `npm run generate:icons`.

## Authenticated Pilot Setup

The app remains a local demo until both Supabase environment variables are configured. Local imports have a JSON backup/restore path. With Supabase configured, unauthenticated users see Google sign-in; authenticated users without unit membership see an access-pending screen. Outings and rosters are saved in separate unit-scoped rows. This code has not been tested against a live Supabase project; see the [deployment runbook](docs/DEPLOYMENT.md) before provisioning real data.

## Spreadsheet Import

Use **Import sheets** and step through Staff Roster, Patrol Roster, and Reference Data. Paste tab-separated ranges or choose CSV/TSV files. The import is stored in this browser only. The first imported outing defaults to placeholder 2027 dates and marks all imported people as attending; confirm participant type, attendance, patrol leadership, Ranger/Greybeard membership, dates, and location before relying on its suggestions.

Do not use the local import with a shared or public device. Real roster data is not sent to Supabase because authenticated, unit-scoped persistence has not yet been configured. Never commit real roster data or credentials.

## Project Notes

- [Product requirements](docs/PRODUCT.md)
- [Domain glossary](GLOSSARY.md)
- [Architecture decisions](docs/DECISIONS.md)
- [Architecture](docs/ARCHITECTURE.md)
- [Domain model](docs/DOMAIN_MODEL.md)
- [Roadmap](docs/ROADMAP.md)
- [Wood Badge ticket](docs/WOOD_BADGE.md)
- [Hosting research](docs/RESEARCH_HOSTING.md)

The original Google Apps Script experiment remains in `outpostRoster.js` as a historical reference. It runs in Google Apps Script, not as the PWA.

Outpost supplements troop processes and does not replace official registration, permission forms, medical forms, or safety procedures. It is not an official Scouting America product.

## License

This is free and unencumbered software released into the public domain.

Anyone is free to copy, modify, publish, use, compile, sell, or distribute this software, either in source code form or as a compiled binary, for any purpose, commercial or non-commercial, and by any means.

For more information, please refer to <http://unlicense.org/>

## Contact

For questions or support, please contact [shawncothran](mailto:asliceofpizza@gmail.com).
