# Domain Model

The core domain is an **outing plan**. The app plans a temporary event; it does not manage permanent troop patrol membership or official registration.

## Entities

- **Unit** owns reusable people, family relationships, duty-role definitions, and equipment checklist templates. A unit is the privacy boundary.
- **Person** represents a participant known to a unit. A person has a name and a participation classification relevant to planning: Scout, adult staff, Ranger, or youth camp leader. “Adult” does not imply Greybeard membership.
- **Family relationship** links a parent or guardian person to a Scout person. It is reusable across outings and supports the optional parent-visit preference.
- **Outing** owns dates, location, participants, camp-specific patrols, meals, assignments, and equipment responsibilities.
- **Camp patrol** belongs to exactly one outing. A Scout is assigned to at most one Scout patrol in that outing. Patrol names do not identify a patrol across outings.
- **Meal** belongs to one outing and has one service mode: troop-wide or patrol-prepared. A menu is either shared across Scout patrols or separately attached to each patrol. Recipe notes are freeform text.
- **Duty role definition** is reusable unit configuration. An outing uses a copy of the role settings so later template edits do not rewrite existing plans.
- **Duty assignment** connects one person to one role, meal/day, and optional camp patrol. Repeated assignments of a role represent multiple required people. Locks belong to assignments or their owning section.
- **Equipment item** is a reusable checklist entry copied into an outing. Its responsibility is a person; patrol leader is the display fallback for unassigned patrol equipment. Provided equipment needs no assignee.
- **Latrine assignment** connects one outing day to one Scout patrol and one staff participant.

## Value concepts

- Meal service mode: `troop-wide` or `patrol-prepared`.
- Participation classification distinguishes a Ranger from Greybeards and from SPL/ASPL, even when legal age overlaps.
- Meal-specific attendance is separate from outing attendance and visit eligibility.
- Equipment `provided` is separate from assignment. No readiness status or physical asset inventory is modeled in the MVP.
- Lock state is explicit and does not change just because an assignment was manually edited.

## Assignment rules

- Generation replaces unlocked suggestions and preserves locked assignments. Youth leaders remain the decision makers and can edit any assignment.
- Patrol duty suggestions favor broad Scout participation, balanced workload, and variety; one Scout may hold multiple duties in a meal when needed, but this is not preferred.
- Each visitor can be with at most one Scout patrol per meal. Head cooks and assistant cooks remain with the Greybeards for that meal.
- Rangers and Greybeards use the same staff eligibility and fairness rules for visits and staff duties; Ranger-first is specific to the latrine staff preference.
- Visitor count is a planner-selected target. SPL and ASPL may visit together; parent/Scout visits and varied pairings are preferences, not blocking requirements.
- Latrine duty assigns a Scout patrol and a staff participant per configured day, preferring Rangers before Greybeards.
- The dashboard describes missing decisions as action items, not a completion percentage.

## Import mapping

The local CSV/TSV importer maps Staff Roster to people and guardian links; Patrol Roster to camp patrol membership and SPL/ASPL; Reference Data to meal names, role definitions, latrine days, exclusions, eating-only constraints, and patrol names. It cannot infer current attendance, Ranger identity, Greybeard membership, or actual 2027 dates; those remain explicit planner decisions.