# Roadmap

## M0 · Planning prototype

- [x] Establish the domain glossary and product decisions.
- [x] Build an installable Vite PWA shell and privacy-labeled local workspace.
- [x] Provide synthetic Outpost and patrol-menu examples.
- [x] Import the three Google Sheets tabs locally as CSV/TSV or paste.
- [x] Edit camp patrol membership, leaders, family links, meal formats/menus, absences, visits, duties, equipment, and latrine rota.
- [x] Suggest duty, visit, and latrine assignments with lock handling.
- [x] Generate a section-selectable print/PDF plan.
- [x] Add Google OAuth and unit-scoped Supabase persistence code behind env configuration.
- [x] Add an RLS migration and a manual provisioning/verification runbook.
- [ ] Confirm the imported Outpost structure and mapping with the planner.

## M1 · Secure pilot backend

- [ ] Create Supabase project, configure Google OAuth, and test a real sign-in.
- [ ] Apply migration, provision the unit and initial leaders, and test cross-unit denial for every operation.
- [ ] Verify concurrent edits to different outings do not overwrite one another.
- [ ] Confirm deployment environment config never falls back to local roster mode.
- [ ] Verify membership revocation and RLS behavior against a live Supabase project.
- [ ] Agree privacy/retention terms, export semantics, independent backups, and complete a restore drill before real-data pilot.

## M2 · Handbook output (candidate extension)

- [ ] Reuse outing data to generate handbook sections without duplicating structured assignments as prose.
- [ ] Add reusable unit narrative templates copied into each outing.
- [ ] Offer an optional missing-materials review and editable DOCX plus print-ready PDF.
- [ ] Confirm scope and contents against the current Outpost staff manual.

## M3 · Pilot usability and field test

- [ ] Validate scheduling output with Troop 55 leadership and youth leaders.
- [ ] Validate PWA installation on iOS Safari and Android Chrome.
- [ ] Exercise export, print readability, service-worker updates, and offline plan access on camp devices.
- [ ] Run the first real outing; collect youth/adult feedback; adjust priorities.
- [ ] Run a second outing and assess Wood Badge success criteria.

## Later

- [ ] Evaluate authorized TroopMaster import options.
- [ ] Evaluate Capacitor packaging only if app-store distribution becomes necessary.
- [ ] Explore broader troop workflows; Cub-pack input remains exploratory.