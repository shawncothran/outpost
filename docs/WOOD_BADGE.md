# Wood Badge Ticket

This project supports one of the user's Wood Badge ticket goals for Scouting America course MT-72.

## Goal

Deliver a deployed, practical outing-planning tool that reduces coordination overhead while keeping Scouts in the lead.

## Measures

- Deploy an MVP by March 2027.
- Use it to plan and coordinate at least two Scout outings by September 2027.
- Gather feedback from youth and adult leaders after each outing and incorporate it.

## Guardrails

- The tool helps leaders see assignments and gaps; it does not replace youth decisions.
- It supplements official registration, permission, medical, and safety processes.
- Collect the minimum personal data needed for planning and keep roster data private.
- A working, field-tested MVP is the deliverable; a commercial or comprehensive troop-management product is not the goal.

## Current status

The PWA includes synthetic Outpost and backpacking examples, a guided import of the historical Google Sheets, assignment suggestions, and printable plans. Google Auth, Supabase persistence, and unit-scoped RLS are implemented in code but have not yet been connected to or verified against a live project. A shared real-data pilot remains gated on that verification, privacy review, and tested backup/restore.