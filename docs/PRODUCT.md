# Product

## Confirmed: Pilot Users

- The app will be used by a leader; no specific leadership position is designated as its operator.
- Initial usage will be limited to one or a few users, with hosting costs kept as close to free as practical.
- Occasional slow first loads from a free-tier host are acceptable for the pilot; data must remain durable and backed up.
- A free-tier Supabase project may pause after inactivity and require the owner to resume it; this is acceptable for the pilot.
- Use managed hosting, subject to privacy, security, and backup review.
- Managed database and authentication services are acceptable if troop data can be exported and provider privacy and backup terms are reviewed.
- Individually authorized leader accounts are acceptable for the MVP. Youth accounts require a separate safety and privacy review; not every Scout needs an account.
- Google sign-in is sufficient for the first pilot's authorized leaders.
- An installable PWA is the current MVP direction; native app-store releases are not required for the pilot.
- The MVP can assume one leader edits a particular camp at a time.
- The project owner can maintain the pilot's authorized-leader list without an in-app administration screen or invitation workflow.
- Authorized leaders in a troop can edit the whole camp plan; the MVP does not restrict editing by patrol leadership position.
- Each unit's people and camp plans are private to its authorized leaders.
- The pilot uses one deployment for multiple units, with units and authorized leaders added manually. The MVP focuses on troops; Cub-pack participation is exploratory feedback.
- Leaders can delete people and old camps; automatic retention rules are not required for the MVP. Review deletion and backup handling for privacy.
- Deleting a person also removes their identifying information from past camp plans; affected duties remain visible as unassigned.

## Confirmed: Patrol Organization

- Scouts can be reorganized into camp-specific patrols to keep patrols appropriately sized.
- Patrols belong to a particular camp; a similarly named patrol at another camp has separate membership.
- A Scout belongs to at most one camp patrol at a time and may remain unassigned during planning.
- Each Scout patrol has a patrol leader and an assistant patrol leader selected from its Scouts; those positions may remain unassigned during planning.
- Standing troop patrol membership is outside the application's scope.
- Keep a reusable list of people for selecting participants across camps, with manual entry and CSV import for the MVP. Investigate TroopMaster integration separately; it is not a required source of truth.
- Retain parent or guardian relationships with Scouts across camps so they do not need to be re-entered. Troop 55 has never had and will not have women leaders; this is not an application restriction.
- Adjustments to a reusable duty role for a camp apply only to that camp.
- Later changes to a reusable duty role definition do not change camps already created.

## Confirmed: Outpost Camp Meal Assignments

- Some attending adults are Rangers rather than Greybeards; adult status alone does not determine Greybeard membership.
- Rangers and Greybeards have equal eligibility and rotation weight for Scout-patrol meal visits and staff duties. Rangers' separate patrol reflects where they live, not a different assignment category.
- A planner can mark a staff member as Attend only: they remain present and eligible for patrol meal visits but are exempt from staff jobs and latrine duty.
- Import the historical Excluded Staff column as Attend only; Eating Only Staff remain out of jobs and patrol visits while still attending camp meals.
- At Outpost Camp, SPL and ASPL are camp staff and do not belong to a patrol. They can participate in patrol meal visits.
- The generator creates assignments that youth leaders can review and edit as the plan; there is no separate approval status.
- The generator can create patrol cooking and cleanup duties for patrol leaders to review and edit.
- Leaders can lock individual assignments or entire sections.
- A locked assignment remains unchanged if it becomes invalid; the app flags it for a leader to resolve.
- When a lock prevents conflict resolution, the generator can suggest an assignment to unlock; the leader decides whether to do so. Do not describe a suggestion as the only solution unless that is established.
- Manually editing an assignment does not automatically lock it.
- Regeneration replaces unlocked assignments and leaves locked assignments unchanged, without a separate preview state.
- Patrol visits are scheduled for patrol-prepared meals, not troop-wide meals. At Outpost Camp, all lunches and one dinner are troop-wide.
- At Outpost Camp, quartermasters provide a common menu, ingredients, and recipes for patrol-prepared meals; planners enter the shared menu once per meal for the Scout patrols and Greybeards. Cooking competitions often occur.
- The MVP also supports different menus by patrol for outings that need them.
- Each shared or patrol-specific menu can include freeform recipe details or a reference to an existing recipe.
- Recipe details are text-only for the MVP; file uploads are out of scope.
- Ingredient lists, shopping lists, and ingredient scaling are outside the MVP; the existing recipe book and quartermasters handle them.
- For the MVP, each scheduled meal is either patrol-prepared or troop-wide.
- Planners choose a target number of staff visitors per Scout patrol for the camp; the app can recommend a target based on meal-level availability, attendance, and cooking duties. SPL and ASPL can be among the visitors. Flag shortfalls.
- Scouts are expected at all their patrol's meals. Planners can record meals an attending Scout or adult will miss; assignments and serving quantities should reflect meal attendance.
- A Scout patrol's serving count includes its attending Scouts and staff visiting that meal; each person is counted where they are scheduled to eat.
- A Greybeard can eat with only one patrol at a meal.
- Planners can mark a Greybeard unavailable to visit a Scout patrol at individual meals, independently of their role; this does not necessarily mean they miss the meal.
- A Greybeard serving as head cook or assistant cook eats with the adult patrol for that meal.
- Multiple people can be assigned the same duty role for the same meal, such as two assistant cooks.
- Planners can specify how many people a duty needs, using a common default and adjustments by patrol, so the app can identify incomplete coverage.
- A person can hold multiple duties for the same meal, but this is uncommon and not preferred.
- Prefer to distribute patrol duties evenly among the patrol's Scouts over camp; patrol leaders can adjust assignments.
- Patrol leaders and assistant patrol leaders participate in the meal-duty rotation alongside other Scouts.
- Strongly prefer broad participation and duty variety: give as many Scouts as possible opportunities to try as many different responsibilities as practical.
- Prefer a fair, varied distribution of staff duties among available Greybeards, subject to their other camp responsibilities and availability.
- SPL and ASPL also participate in the staff duty rotation, subject to their other responsibilities.
- Prefer to assign SPL and ASPL to the same staff duty, subject to availability.
- Aim for each attending parent or guardian to eat once with each patrol containing their attending Scout, at a meal when the Scout is present. This is a bonus: an exception to Scout meal attendance does not require an additional visit. An unmet target may be surfaced as low-priority information.
- Prefer visits to different Scout patrols, but allow repeats when needed.
- Prefer varied pairs of Greybeards, but allow repeats when needed.
- Prefer SPL and ASPL to visit the same patrol together; youth leaders can change the proposal.
- Prefer to distribute Scout-patrol meal visits evenly among available Greybeards, subject to attendance and other scheduling rules.

The visitor target alone does not establish youth protection compliance. Verify applicable policies and visitor groupings.

## Confirmed: Outpost Camp Latrine Duty

- Assign one Scout patrol and one staff member to latrine duty for each day; adults participate as staff, not as the patrol assignment.
- Select latrine staff randomly from eligible adults and Rangers, while preferring an even workload. There is no category priority.
- Prefer to distribute latrine duty evenly across Scout patrols and available staff; assignments remain editable.

## Confirmed: Offline Use

- A printable or downloadable outing plan is sufficient for offline use in the MVP; offline editing is not required.
- The printable outing plan includes entered recipe notes; external links may not be available offline.
- Leaders can distribute printed or downloaded plans to attending Scouts and their families without requiring each recipient to have an app account.
- Leaders can choose which sections to include in each printed or downloaded plan; this does not create separate sharing permissions.

## Confirmed: Equipment

- Use a checklist of needed equipment and responsibility; the MVP does not track readiness or individual physical assets.
- A camp can start from a reusable checklist template and edit its own copy without changing the template.
- Equipment that needs someone to bring it is assigned to a person. For patrol equipment without an explicit assignee, show the patrol leader as responsible.
- Track each patrol's shared equipment separately.
- Some patrol equipment is provided by the troop, such as chuck boxes already in the trailer. Provided equipment does not need someone assigned to bring it.
- Flag shared equipment that is neither provided nor assigned to a responsible person.
- The MVP does not separately track whether an assigned person agreed to bring equipment.
- Individual packing lists and their distribution are outside the MVP.

## Confirmed: Planning Dashboard

- Show a list of items needing attention without calculating a completion percentage.

## Proposed Extension: Handbook Builder

- Generate an outing handbook from existing outing data plus optional editable narrative sections; do not re-enter patrols, meals, or assignments as prose.
- For Outpost, candidate narrative sections include staff positions and responsibilities, daily routines, class/program schedule, and campfire plans.
- After roster and patrol setup, offer an optional, skippable review of missing handbook materials instead of blocking the outing workflow.
- Provide an editable document export and a print-ready PDF. Handbook templates are copied into an outing so changes to a reusable template do not rewrite older handbooks.
- Keep official safety policies, medical information, emergency-contact records, and permission forms out of the generated handbook workflow.

## Working Assumptions

- Rangers usually have their own patrol at Outpost Camp; confirm this with the troop.
