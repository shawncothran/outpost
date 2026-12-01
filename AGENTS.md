# Repository Guidance

## Project

Outpost is a youth-led Scout outing planner. Keep implementation focused on practical outing workflows and the confirmed requirements in `docs/PRODUCT.md`. Read `docs/DOMAIN_MODEL.md` before changing core entities or assignment behavior; record significant decisions in `docs/DECISIONS.md`.

## Data safety

- Never commit real Scout/adult rosters, family links, OAuth tokens, or service-role credentials.
- Without Supabase environment configuration, spreadsheet imports stay in the current browser. With configuration, import writes to the authenticated unit workspace; do not use real data until live Google Auth and RLS have been verified.
- Use invented names in tests and fixtures.
- Keep service-worker caching limited to static application assets. Do not cache roster responses.

## Development

- Runtime: Node.js 26 LTS.
- Install: `npm install`.
- Run: `npm run dev`.
- Verify: `npm run build && npm test`.
- Generate icons after changing `public/icons/outpost.svg`: `npm run generate:icons`.
- Use conventional commits. Do not create releases/tags without an explicit release decision.