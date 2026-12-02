import {
  AlertCircle,
  ArrowUpRight,
  Check,
  ChevronDown,
  Download,
  Droplets,
  LockKeyhole,
  Plus,
  Printer,
  Trash2,
  Upload,
  UnlockKeyhole,
  UsersRound,
  Utensils,
  WandSparkles,
} from "lucide-react";
import { useState, type FormEvent } from "react";
import {
  getMealServingCount,
  getRecommendedVisitorTarget,
  getRequiredPeopleCount,
} from "../domain/planning";
import { applyEquipmentTemplates } from "../domain/equipmentTemplates";
import type {
  CampPatrol,
  CampPatrolKind,
  DutyRole,
  EquipmentTemplate,
  EquipmentItem,
  Meal,
  Person,
  PersonKind,
  PlanningIssue,
  UnitWorkspace,
  Outing,
} from "../domain/model";

type BaseProps = {
  workspace: UnitWorkspace;
  outing: Outing;
  onOutingChange: (outing: Outing) => void;
};

type OverviewProps = BaseProps & {
  issues: PlanningIssue[];
  onNavigate: (section: string) => void;
};

const STAFF_KINDS = new Set<PersonKind>(["adult", "ranger", "youth-leader"]);
const PERSON_KIND_LABELS: Record<PersonKind, string> = {
  scout: "Scout",
  adult: "Adult staff",
  ranger: "Ranger",
  "youth-leader": "Youth staff",
};

function displayDate(value: string) {
  if (!value) return "Date to be set";
  return new Intl.DateTimeFormat("en-US", {
    month: "short",
    day: "numeric",
  }).format(new Date(`${value}T12:00:00`));
}

function countAttendingInPatrol(outing: Outing, patrol: CampPatrol) {
  return patrol.memberIds.filter((id) => outing.attendeeIds.includes(id))
    .length;
}

export function OverviewPanel({
  workspace,
  outing,
  onOutingChange,
  issues,
  onNavigate,
}: OverviewProps) {
  const nextMeals = [...outing.meals]
    .sort((left, right) =>
      `${left.day}${left.time}`.localeCompare(`${right.day}${right.time}`),
    )
    .slice(0, 3);
  const patrolCount = outing.patrols.filter(
    (patrol) => patrol.kind === "scout",
  ).length;
  const attendingScouts = workspace.people.filter(
    (person) =>
      person.kind === "scout" && outing.attendeeIds.includes(person.id),
  ).length;
  const groupedIssues = [
    ...issues.reduce((groups, issue) => {
      groups.set(issue.section, [...(groups.get(issue.section) ?? []), issue]);
      return groups;
    }, new Map<string, PlanningIssue[]>()),
  ];
  const issueLabels: Record<string, { label: string; route: string }> = {
    people: { label: "People", route: "people" },
    patrols: { label: "Patrol organization", route: "patrols" },
    meals: { label: "Meals & visitors", route: "meals" },
    duties: { label: "Duties & latrines", route: "duties" },
    equipment: { label: "Equipment", route: "equipment" },
  };

  return (
    <div className="overview-grid">
      <section className="summary-strip" aria-label="Outing summary">
        <div className="summary-stat">
          <span>Attending Scouts</span>
          <strong>{attendingScouts}</strong>
        </div>
        <div className="summary-stat">
          <span>Camp patrols</span>
          <strong>{patrolCount}</strong>
        </div>
        <div className="summary-stat">
          <span>Meals planned</span>
          <strong>{outing.meals.length}</strong>
        </div>
        <div className="summary-stat">
          <span>Action areas</span>
          <strong className={groupedIssues.length ? "stat-alert" : "stat-good"}>
            {groupedIssues.length}
          </strong>
        </div>
      </section>

      <div className="dashboard-columns">
        <section className="section-panel attention-panel">
          <div className="section-heading">
            <div>
              <p className="eyebrow">Planning list</p>
              <h2>Needs attention</h2>
            </div>
            <span className="section-count">{groupedIssues.length}</span>
          </div>
          {groupedIssues.length ? (
            <ul className="attention-list">
              {groupedIssues.map(([section, sectionIssues]) => (
                <li key={section}>
                  <AlertCircle size={17} aria-hidden="true" />
                  <button
                    type="button"
                    onClick={() =>
                      onNavigate(issueLabels[section]?.route ?? "overview")
                    }
                  >
                    <strong>{issueLabels[section]?.label ?? section}</strong>
                    <span>
                      {sectionIssues.length} items · {sectionIssues[0]?.title}
                    </span>
                  </button>
                  <ArrowUpRight
                    size={15}
                    aria-hidden="true"
                    className="attention-arrow"
                  />
                </li>
              ))}
            </ul>
          ) : (
            <p className="empty-note">
              <Check size={18} /> Nothing needs attention right now.
            </p>
          )}
        </section>

        <section className="section-panel schedule-panel">
          <div className="section-heading">
            <div>
              <p className="eyebrow">At a glance</p>
              <h2>Coming up</h2>
            </div>
            <button
              className="icon-button"
              type="button"
              aria-label="Open meals"
              onClick={() => onNavigate("meals")}
            >
              <ArrowUpRight size={17} />
            </button>
          </div>
          {nextMeals.length ? (
            <ol className="agenda-list">
              {nextMeals.map((meal) => (
                <li key={meal.id}>
                  <div className="agenda-date">
                    <strong>{displayDate(meal.day).split(" ")[1]}</strong>
                    <span>{displayDate(meal.day).split(" ")[0]}</span>
                  </div>
                  <div className="agenda-copy">
                    <strong>{meal.name}</strong>
                    <span>
                      {meal.time} ·{" "}
                      {meal.service === "troop-wide"
                        ? "Troop-wide"
                        : "Patrol-prepared"}
                    </span>
                  </div>
                  <Utensils size={16} aria-hidden="true" />
                </li>
              ))}
            </ol>
          ) : (
            <p className="empty-note">Add the meals your camp will share.</p>
          )}
          <button
            className="text-button"
            type="button"
            onClick={() => onNavigate("meals")}
          >
            Open meal plan <ArrowUpRight size={14} />
          </button>
        </section>
      </div>

      <section className="outing-facts">
        <div>
          <p className="eyebrow">Where</p>
          <strong>{outing.location || "Location to be decided"}</strong>
        </div>
        <div>
          <p className="eyebrow">When</p>
          <strong>
            {displayDate(outing.startsOn)} – {displayDate(outing.endsOn)}
          </strong>
        </div>
        <button
          className="quiet-button"
          type="button"
          onClick={() => onNavigate("plan")}
        >
          <Printer size={16} /> View outing plan
        </button>
      </section>
      <details className="section-panel outing-editor">
        <summary>Edit outing details</summary>
        <div className="outing-editor-grid">
          <label className="field-label">
            Outing name
            <input
              value={outing.name}
              onChange={(event) =>
                onOutingChange({ ...outing, name: event.target.value })
              }
            />
          </label>
          <label className="field-label">
            Location
            <input
              value={outing.location}
              onChange={(event) =>
                onOutingChange({ ...outing, location: event.target.value })
              }
              placeholder="Campground or trail"
            />
          </label>
          <label className="field-label">
            Arrive
            <input
              type="date"
              value={outing.startsOn}
              onChange={(event) =>
                onOutingChange({ ...outing, startsOn: event.target.value })
              }
            />
          </label>
          <label className="field-label">
            Depart
            <input
              type="date"
              value={outing.endsOn}
              onChange={(event) =>
                onOutingChange({ ...outing, endsOn: event.target.value })
              }
            />
          </label>
          <label className="field-label outing-description">
            Description
            <textarea
              value={outing.description ?? ""}
              onChange={(event) =>
                onOutingChange({ ...outing, description: event.target.value })
              }
              rows={2}
              placeholder="Camp notes for the plan"
            />
          </label>
        </div>
      </details>
    </div>
  );
}

type PeopleProps = BaseProps & {
  onAddPerson: (person: Person) => void;
  onPeopleChange: (people: Person[]) => void;
  onRemovePerson: (personId: string) => void;
  onDownloadBackup: () => void;
  onRestoreBackup: (file: File) => void;
  allowLocalBackup: boolean;
};

export function PeoplePanel({
  workspace,
  outing,
  onOutingChange,
  onAddPerson,
  onPeopleChange,
  onRemovePerson,
  onDownloadBackup,
  onRestoreBackup,
  allowLocalBackup,
}: PeopleProps) {
  const [name, setName] = useState("");
  const [kind, setKind] = useState<PersonKind>("scout");
  const [search, setSearch] = useState("");
  const addPerson = (event: FormEvent) => {
    event.preventDefault();
    const trimmed = name.trim();
    if (!trimmed) return;
    onAddPerson({ id: crypto.randomUUID(), name: trimmed, kind });
    setName("");
  };
  const updateGuardians = (personId: string, guardianId: string) => {
    const person = workspace.people.find((item) => item.id === personId);
    if (!person) return;
    const guardianIds = guardianId ? [guardianId] : [];
    const updated = { ...person, guardianIds };
    const people = workspace.people.map((item) =>
      item.id === personId ? updated : item,
    );
    onPeopleChange(people);
  };
  const setStaffParticipation = (
    personId: string,
    value: "available" | "eating-only" | "attend-only",
  ) =>
    onOutingChange({
      ...outing,
      dutyExemptPersonIds:
        value === "attend-only"
          ? [
              ...new Set([
                ...(outing.dutyExemptPersonIds ?? []).filter(
                  (id) => id !== personId,
                ),
                personId,
              ]),
            ]
          : (outing.dutyExemptPersonIds ?? []).filter((id) => id !== personId),
      eatingOnlyStaffIds:
        value === "eating-only"
          ? [
              ...new Set([
                ...(outing.eatingOnlyStaffIds ?? []).filter(
                  (id) => id !== personId,
                ),
                personId,
              ]),
            ]
          : (outing.eatingOnlyStaffIds ?? []).filter((id) => id !== personId),
    });
  const visiblePeople = workspace.people.filter((person) =>
    person.name.toLowerCase().includes(search.toLowerCase()),
  );
  const guardians = workspace.people.filter(
    (person) => person.kind === "adult" || person.kind === "ranger",
  );

  return (
    <div className="view-stack">
      <section className="section-panel add-person-panel">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Unit roster</p>
            <h2>Add a person</h2>
          </div>
          <div className="people-actions">
            {allowLocalBackup && (
              <>
                <button
                  className="quiet-button"
                  type="button"
                  aria-label="Download local backup"
                  onClick={onDownloadBackup}
                >
                  <Download size={15} />
                  <span>Backup</span>
                </button>
                <label className="quiet-button restore-backup-button">
                  <Upload size={15} />
                  <span>Restore</span>
                  <input
                    type="file"
                    accept="application/json,.json"
                    onChange={(event) => {
                      const file = event.currentTarget.files?.[0];
                      if (file) onRestoreBackup(file);
                      event.currentTarget.value = "";
                    }}
                  />
                </label>
              </>
            )}
            <UsersRound size={20} />
          </div>
        </div>
        <form className="inline-form people-form" onSubmit={addPerson}>
          <label className="field-label">
            Name
            <input
              value={name}
              onChange={(event) => setName(event.target.value)}
              placeholder="First and last name"
              autoComplete="off"
            />
          </label>
          <label className="field-label">
            Type
            <select
              value={kind}
              onChange={(event) => setKind(event.target.value as PersonKind)}
            >
              {Object.entries(PERSON_KIND_LABELS).map(([value, label]) => (
                <option key={value} value={value}>
                  {label}
                </option>
              ))}
            </select>
          </label>
          <button className="primary-button compact-button" type="submit">
            <Plus size={16} /> Add
          </button>
        </form>
      </section>
      <section className="section-panel roster-panel">
        <div className="section-heading roster-heading">
          <div>
            <p className="eyebrow">Participants</p>
            <h2>Who’s coming?</h2>
          </div>
          <span className="muted-count">
            {outing.attendeeIds.length} selected
          </span>
        </div>
        <label className="search-field">
          <span className="sr-only">Search people</span>
          <input
            value={search}
            onChange={(event) => setSearch(event.target.value)}
            placeholder="Find someone"
          />
        </label>
        <div className="people-list">
          {visiblePeople.map((person) => {
            const attending = outing.attendeeIds.includes(person.id);
            const guardianId = person.guardianIds?.[0] ?? "";
            return (
              <article
                className={`person-row ${attending ? "is-attending" : ""}`}
                key={person.id}
              >
                <label className="person-attendance">
                  <input
                    type="checkbox"
                    checked={attending}
                    onChange={(event) =>
                      onOutingChange({
                        ...outing,
                        attendeeIds: event.target.checked
                          ? [...outing.attendeeIds, person.id]
                          : outing.attendeeIds.filter((id) => id !== person.id),
                      })
                    }
                  />
                  <span className="check-indicator">
                    <Check size={13} />
                  </span>
                </label>
                <div className="person-avatar" aria-hidden="true">
                  {person.name
                    .split(" ")
                    .map((part) => part[0])
                    .slice(0, 2)
                    .join("")}
                </div>
                <div className="person-main">
                  <strong>{person.name}</strong>
                  <span>{person.leadershipRole ?? "Camp participant"}</span>
                </div>
                <label className="person-kind">
                  <span className="sr-only">
                    Participant type for {person.name}
                  </span>
                  <select
                    value={person.kind}
                    onChange={(event) =>
                      onPeopleChange(
                        workspace.people.map((item) =>
                          item.id === person.id
                            ? {
                                ...item,
                                kind: event.target.value as PersonKind,
                              }
                            : item,
                        ),
                      )
                    }
                  >
                    {Object.entries(PERSON_KIND_LABELS).map(
                      ([value, label]) => (
                        <option value={value} key={value}>
                          {label}
                        </option>
                      ),
                    )}
                  </select>
                </label>
                {STAFF_KINDS.has(person.kind) && (
                  <label className="staff-participation">
                    <span className="sr-only">
                      Assignment availability for {person.name}
                    </span>
                    <select
                      value={
                        outing.dutyExemptPersonIds?.includes(person.id)
                          ? "attend-only"
                          : outing.eatingOnlyStaffIds?.includes(person.id)
                            ? "eating-only"
                            : "available"
                      }
                      onChange={(event) =>
                        setStaffParticipation(
                          person.id,
                          event.target.value as
                            "available" | "eating-only" | "attend-only",
                        )
                      }
                    >
                      <option value="available">Available</option>
                      <option value="eating-only">Eating only</option>
                      <option value="attend-only">No jobs · visits OK</option>
                    </select>
                  </label>
                )}
                {person.kind === "scout" && (
                  <label className="guardian-select">
                    <span>Parent / guardian</span>
                    <select
                      value={guardianId}
                      onChange={(event) =>
                        updateGuardians(person.id, event.target.value)
                      }
                      aria-label={`Parent or guardian for ${person.name}`}
                    >
                      <option value="">Not linked</option>
                      {guardians.map((guardian) => (
                        <option value={guardian.id} key={guardian.id}>
                          {guardian.name}
                        </option>
                      ))}
                    </select>
                  </label>
                )}
                <button
                  className="person-delete"
                  type="button"
                  aria-label={`Delete ${person.name} from this unit`}
                  title="Delete person"
                  onClick={() => onRemovePerson(person.id)}
                >
                  <Trash2 size={15} />
                </button>
              </article>
            );
          })}
        </div>
      </section>
    </div>
  );
}

type PatrolsProps = BaseProps;

export function PatrolsPanel({
  workspace,
  outing,
  onOutingChange,
}: PatrolsProps) {
  const [newPatrol, setNewPatrol] = useState("");
  const [newKind, setNewKind] = useState<CampPatrolKind>("scout");
  const assignMember = (personId: string, patrolId: string) => {
    const patrols = outing.patrols.map((patrol) => ({
      ...patrol,
      memberIds:
        patrol.id === patrolId
          ? [...new Set([...patrol.memberIds, personId])]
          : patrol.memberIds.filter((id) => id !== personId),
      patrolLeaderId:
        patrol.patrolLeaderId === personId && patrol.id !== patrolId
          ? undefined
          : patrol.patrolLeaderId,
      assistantLeaderId:
        patrol.assistantLeaderId === personId && patrol.id !== patrolId
          ? undefined
          : patrol.assistantLeaderId,
    }));
    onOutingChange({ ...outing, patrols });
  };
  const moveablePeople = workspace.people.filter(
    (person) => person.kind !== "youth-leader",
  );
  const addPatrol = (event: FormEvent) => {
    event.preventDefault();
    const patrolName = newPatrol.trim();
    if (!patrolName) return;
    onOutingChange({
      ...outing,
      patrols: [
        ...outing.patrols,
        {
          id: crypto.randomUUID(),
          name: patrolName,
          kind: newKind,
          memberIds: [],
        },
      ],
    });
    setNewPatrol("");
  };

  return (
    <div className="view-stack">
      <section className="section-panel">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Camp-specific groups</p>
            <h2>Organize patrols</h2>
          </div>
          <span className="muted-count">
            Youth leaders stay outside patrols
          </span>
        </div>
        <form className="inline-form" onSubmit={addPatrol}>
          <label className="field-label">
            Patrol name
            <input
              value={newPatrol}
              onChange={(event) => setNewPatrol(event.target.value)}
              placeholder="e.g. Falcons"
            />
          </label>
          <label className="field-label">
            Group type
            <select
              value={newKind}
              onChange={(event) =>
                setNewKind(event.target.value as CampPatrolKind)
              }
            >
              <option value="scout">Scout patrol</option>
              <option value="greybeards">Greybeards</option>
              <option value="rangers">Rangers</option>
            </select>
          </label>
          <button className="primary-button compact-button" type="submit">
            <Plus size={16} /> Add patrol
          </button>
        </form>
      </section>
      <div className="patrol-grid">
        {outing.patrols.map((patrol) => {
          const members = moveablePeople.filter((person) =>
            patrol.memberIds.includes(person.id),
          );
          const leaderChoices = members.filter(
            (person) => person.kind === "scout",
          );
          return (
            <section className="section-panel patrol-panel" key={patrol.id}>
              <div className="section-heading">
                <div>
                  <p className="eyebrow">
                    {patrol.kind === "scout"
                      ? "Scout patrol"
                      : patrol.kind === "rangers"
                        ? "Ranger patrol"
                        : "Adult patrol"}
                  </p>
                  <h2>{patrol.name}</h2>
                </div>
                <span className="patrol-count">{members.length}</span>
              </div>
              {patrol.kind === "scout" && (
                <div className="leadership-fields">
                  <label className="field-label">
                    Patrol leader
                    <select
                      value={patrol.patrolLeaderId ?? ""}
                      onChange={(event) =>
                        onOutingChange({
                          ...outing,
                          patrols: outing.patrols.map((item) =>
                            item.id === patrol.id
                              ? {
                                  ...item,
                                  patrolLeaderId:
                                    event.target.value || undefined,
                                }
                              : item,
                          ),
                        })
                      }
                    >
                      <option value="">Choose Scout</option>
                      {leaderChoices.map((person) => (
                        <option key={person.id} value={person.id}>
                          {person.name}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="field-label">
                    Assistant patrol leader
                    <select
                      value={patrol.assistantLeaderId ?? ""}
                      onChange={(event) =>
                        onOutingChange({
                          ...outing,
                          patrols: outing.patrols.map((item) =>
                            item.id === patrol.id
                              ? {
                                  ...item,
                                  assistantLeaderId:
                                    event.target.value || undefined,
                                }
                              : item,
                          ),
                        })
                      }
                    >
                      <option value="">Choose Scout</option>
                      {leaderChoices.map((person) => (
                        <option key={person.id} value={person.id}>
                          {person.name}
                        </option>
                      ))}
                    </select>
                  </label>
                </div>
              )}
              <div className="patrol-members">
                {members.length ? (
                  members.map((person) => (
                    <div className="member-chip" key={person.id}>
                      <span>{person.name}</span>
                      <button
                        className="member-remove"
                        type="button"
                        aria-label={`Remove ${person.name} from ${patrol.name}`}
                        onClick={() => assignMember(person.id, "")}
                      >
                        ×
                      </button>
                    </div>
                  ))
                ) : (
                  <p className="empty-note">No one assigned yet.</p>
                )}
              </div>
              <label className="field-label add-member-field">
                Add or move someone
                <select
                  value=""
                  onChange={(event) =>
                    event.target.value &&
                    assignMember(event.target.value, patrol.id)
                  }
                >
                  <option value="">Choose person</option>
                  {moveablePeople
                    .filter((person) => !patrol.memberIds.includes(person.id))
                    .map((person) => (
                      <option key={person.id} value={person.id}>
                        {person.name} · {PERSON_KIND_LABELS[person.kind]}
                      </option>
                    ))}
                </select>
              </label>
              {patrol.kind !== "scout" && (
                <p className="note-line">
                  Adults and Rangers participate as staff; these camp patrols do
                  not get Scout cooking duties.
                </p>
              )}
            </section>
          );
        })}
      </div>
      <section className="section-panel unassigned-panel">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Still to place</p>
            <h2>Unassigned Scouts</h2>
          </div>
          <span className="muted-count">
            {
              workspace.people.filter(
                (person) =>
                  person.kind === "scout" &&
                  outing.attendeeIds.includes(person.id) &&
                  !outing.patrols.some(
                    (patrol) =>
                      patrol.kind === "scout" &&
                      patrol.memberIds.includes(person.id),
                  ),
              ).length
            }
          </span>
        </div>
        <div className="unassigned-list">
          {workspace.people
            .filter(
              (person) =>
                person.kind === "scout" &&
                outing.attendeeIds.includes(person.id) &&
                !outing.patrols.some(
                  (patrol) =>
                    patrol.kind === "scout" &&
                    patrol.memberIds.includes(person.id),
                ),
            )
            .map((person) => (
              <span className="member-chip" key={person.id}>
                {person.name}
              </span>
            ))}
        </div>
      </section>
    </div>
  );
}

type MealsProps = BaseProps;

export function MealsPanel({ workspace, outing, onOutingChange }: MealsProps) {
  const [mealName, setMealName] = useState("");
  const [mealDay, setMealDay] = useState(outing.startsOn);
  const [mealTime, setMealTime] = useState("18:00");
  const [mealService, setMealService] =
    useState<Meal["service"]>("patrol-prepared");
  const staff = workspace.people.filter(
    (person) =>
      STAFF_KINDS.has(person.kind) &&
      outing.attendeeIds.includes(person.id) &&
      !outing.eatingOnlyStaffIds?.includes(person.id),
  );
  const scoutPatrols = outing.patrols.filter(
    (patrol) => patrol.kind === "scout",
  );
  const editMeal = (mealId: string, update: (meal: Meal) => Meal) =>
    onOutingChange({
      ...outing,
      meals: outing.meals.map((meal) =>
        meal.id === mealId ? update(meal) : meal,
      ),
    });
  const setService = (meal: Meal, service: Meal["service"]) => {
    const shared = meal.menus.find((menu) => menu.patrolId === null) ??
      meal.menus[0] ?? { patrolId: null, title: "", recipeNotes: "" };
    const menus =
      service === "troop-wide"
        ? [{ ...shared, patrolId: null }]
        : meal.menus.length
          ? meal.menus
          : [{ patrolId: null, title: "", recipeNotes: "" }];
    editMeal(meal.id, (current) => ({
      ...current,
      service,
      menus,
      visitorAssignments:
        service === "troop-wide" ? {} : current.visitorAssignments,
    }));
  };
  const updateMenu = (
    meal: Meal,
    patrolId: string | null,
    field: "title" | "recipeNotes",
    value: string,
  ) => {
    const hasPatrolMenus = meal.menus.some((menu) => menu.patrolId !== null);
    const wantedPatrolId = hasPatrolMenus ? patrolId : null;
    const menus = meal.menus.map((menu) =>
      menu.patrolId === wantedPatrolId ? { ...menu, [field]: value } : menu,
    );
    if (!meal.menus.some((menu) => menu.patrolId === wantedPatrolId))
      menus.push({
        patrolId: wantedPatrolId,
        title: field === "title" ? value : "",
        recipeNotes: field === "recipeNotes" ? value : "",
      });
    editMeal(meal.id, (current) => ({ ...current, menus }));
  };
  const addMeal = (event: FormEvent) => {
    event.preventDefault();
    const name = mealName.trim();
    if (!name) return;
    const newMeal: Meal = {
      id: crypto.randomUUID(),
      name,
      day: mealDay,
      time: mealTime,
      service: mealService,
      menus:
        mealService === "patrol-prepared"
          ? [{ patrolId: null, title: "", recipeNotes: "" }]
          : [],
      visitorAssignments: {},
    };
    onOutingChange({ ...outing, meals: [...outing.meals, newMeal] });
    setMealName("");
  };
  const toggleAbsence = (meal: Meal, personId: string, absent: boolean) =>
    editMeal(meal.id, (current) => ({
      ...current,
      absentPersonIds: absent
        ? [...new Set([...(current.absentPersonIds ?? []), personId])]
        : (current.absentPersonIds ?? []).filter((id) => id !== personId),
    }));
  const toggleVisitor = (
    meal: Meal,
    patrolId: string,
    personId: string,
    checked: boolean,
  ) => {
    const assignments = Object.fromEntries(
      Object.entries(meal.visitorAssignments).map(([key, ids]) => [
        key,
        ids.filter((id) => id !== personId),
      ]),
    );
    if (checked)
      assignments[patrolId] = [...(assignments[patrolId] ?? []), personId];
    editMeal(meal.id, (current) => ({
      ...current,
      visitorAssignments: assignments,
    }));
  };
  const toggleVisitorLock = (
    meal: Meal,
    patrolId: string,
    personId: string,
  ) => {
    const key = `${patrolId}:${personId}`;
    const locked = meal.lockedVisitorAssignmentIds ?? [];
    editMeal(meal.id, (current) => ({
      ...current,
      lockedVisitorAssignmentIds: locked.includes(key)
        ? locked.filter((item) => item !== key)
        : [...locked, key],
    }));
  };
  const toggleVisitAvailability = (
    meal: Meal,
    personId: string,
    unavailable: boolean,
  ) =>
    editMeal(meal.id, (current) => ({
      ...current,
      visitorUnavailablePersonIds: unavailable
        ? [
            ...new Set([
              ...(current.visitorUnavailablePersonIds ?? []),
              personId,
            ]),
          ]
        : (current.visitorUnavailablePersonIds ?? []).filter(
            (id) => id !== personId,
          ),
      visitorAssignments: unavailable
        ? Object.fromEntries(
            Object.entries(current.visitorAssignments).map(
              ([patrolId, ids]) => [
                patrolId,
                ids.filter((id) => id !== personId),
              ],
            ),
          )
        : current.visitorAssignments,
      lockedVisitorAssignmentIds: unavailable
        ? current.lockedVisitorAssignmentIds?.filter(
            (key) => !key.endsWith(`:${personId}`),
          )
        : current.lockedVisitorAssignmentIds,
    }));
  const toggleVisitSectionLock = () =>
    onOutingChange({
      ...outing,
      lockedSections: outing.lockedSections.includes("meal-visits")
        ? outing.lockedSections.filter((item) => item !== "meal-visits")
        : [...outing.lockedSections, "meal-visits"],
    });

  return (
    <div className="view-stack">
      <section className="section-panel add-meal-panel">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Camp schedule</p>
            <h2>Add a meal</h2>
          </div>
          <Utensils size={19} />
        </div>
        <form className="meal-form" onSubmit={addMeal}>
          <label className="field-label">
            Meal name
            <input
              value={mealName}
              onChange={(event) => setMealName(event.target.value)}
              placeholder="e.g. Saturday breakfast"
            />
          </label>
          <label className="field-label">
            Day
            <input
              type="date"
              value={mealDay}
              onChange={(event) => setMealDay(event.target.value)}
            />
          </label>
          <label className="field-label">
            Time
            <input
              type="time"
              value={mealTime}
              onChange={(event) => setMealTime(event.target.value)}
            />
          </label>
          <label className="field-label">
            Meal format
            <select
              value={mealService}
              onChange={(event) =>
                setMealService(event.target.value as Meal["service"])
              }
            >
              <option value="patrol-prepared">Patrol-prepared</option>
              <option value="troop-wide">Troop-wide</option>
            </select>
          </label>
          <button className="primary-button compact-button" type="submit">
            <Plus size={16} /> Add meal
          </button>
        </form>
      </section>
      <section className="meal-target-bar">
        <div>
          <p className="eyebrow">Patrol visits</p>
          <strong>Staff visitors per patrol</strong>
        </div>
        <label className="field-label target-field">
          <span className="sr-only">Number of staff visitors per patrol</span>
          <select
            value={outing.visitorTarget}
            onChange={(event) =>
              onOutingChange({
                ...outing,
                visitorTarget: Number(event.target.value),
              })
            }
          >
            {[0, 1, 2, 3, 4].map((target) => (
              <option key={target} value={target}>
                {target === 0 ? "None" : target}
              </option>
            ))}
          </select>
        </label>
        <button
          className="quiet-button"
          type="button"
          onClick={() =>
            onOutingChange({
              ...outing,
              visitorTarget: getRecommendedVisitorTarget(
                outing,
                workspace.people,
              ),
            })
          }
        >
          Suggest target
        </button>
        <button
          className="quiet-button"
          type="button"
          onClick={toggleVisitSectionLock}
        >
          {outing.lockedSections.includes("meal-visits") ? (
            <UnlockKeyhole size={14} />
          ) : (
            <LockKeyhole size={14} />
          )}
          {outing.lockedSections.includes("meal-visits")
            ? "Unlock visits"
            : "Lock visits"}
        </button>
        <p>
          Recommendation considers staff, meal attendance, and cooking duties.
        </p>
      </section>
      <div className="meal-list">
        {outing.meals.map((meal) => (
          <article className="section-panel meal-panel" key={meal.id}>
            <div className="meal-topline">
              <div className="meal-date-marker">
                <strong>{displayDate(meal.day).split(" ")[1]}</strong>
                <span>{displayDate(meal.day).split(" ")[0]}</span>
              </div>
              <label className="meal-name-field">
                <span className="sr-only">Meal name</span>
                <input
                  value={meal.name}
                  onChange={(event) =>
                    editMeal(meal.id, (current) => ({
                      ...current,
                      name: event.target.value,
                    }))
                  }
                />
              </label>
              <label className="meal-format-field">
                <span className="sr-only">Meal format</span>
                <select
                  value={meal.service}
                  onChange={(event) =>
                    setService(meal, event.target.value as Meal["service"])
                  }
                >
                  <option value="patrol-prepared">Patrol-prepared</option>
                  <option value="troop-wide">Troop-wide</option>
                </select>
              </label>
              <label className="meal-time-field">
                <span className="sr-only">Meal time</span>
                <input
                  type="time"
                  value={meal.time}
                  onChange={(event) =>
                    editMeal(meal.id, (current) => ({
                      ...current,
                      time: event.target.value,
                    }))
                  }
                />
              </label>
            </div>
            <div className="meal-menu-grid">
              {meal.service === "troop-wide" ? (
                <>
                  <div className="menu-block">
                    <div className="menu-heading">
                      <span>Troop-wide menu</span>
                      <small>
                        {
                          outing.attendeeIds.filter(
                            (personId) =>
                              !meal.absentPersonIds?.includes(personId),
                          ).length
                        }{" "}
                        servings
                      </small>
                    </div>
                    <label className="field-label">
                      Dish
                      <input
                        value={meal.menus[0]?.title ?? ""}
                        onChange={(event) =>
                          updateMenu(meal, null, "title", event.target.value)
                        }
                        placeholder="Menu name"
                      />
                    </label>
                    <label className="field-label">
                      Recipe / reference
                      <textarea
                        value={meal.menus[0]?.recipeNotes ?? ""}
                        onChange={(event) =>
                          updateMenu(
                            meal,
                            null,
                            "recipeNotes",
                            event.target.value,
                          )
                        }
                        placeholder="Recipe notes, book/page, or link"
                        rows={2}
                      />
                    </label>
                  </div>
                  <p className="note-line">
                    Served together; patrol visit rotations are not scheduled
                    for this meal.
                  </p>
                </>
              ) : meal.menus.some((menu) => menu.patrolId !== null) ? (
                scoutPatrols.map((patrol) => {
                  const menu = meal.menus.find(
                    (item) => item.patrolId === patrol.id,
                  ) ?? { patrolId: patrol.id, title: "", recipeNotes: "" };
                  return (
                    <div className="menu-block" key={patrol.id}>
                      <div className="menu-heading">
                        <span>Menu · {patrol.name}</span>
                        <small>
                          {getMealServingCount(
                            outing,
                            meal.id,
                            patrol.id,
                            workspace.people,
                          )}{" "}
                          servings
                        </small>
                      </div>
                      <label className="field-label">
                        Dish
                        <input
                          value={menu.title}
                          onChange={(event) =>
                            updateMenu(
                              meal,
                              patrol.id,
                              "title",
                              event.target.value,
                            )
                          }
                          placeholder="Menu name"
                        />
                      </label>
                      <label className="field-label">
                        Recipe / reference
                        <textarea
                          value={menu.recipeNotes}
                          onChange={(event) =>
                            updateMenu(
                              meal,
                              patrol.id,
                              "recipeNotes",
                              event.target.value,
                            )
                          }
                          placeholder="Recipe notes, book/page, or link"
                          rows={2}
                        />
                      </label>
                    </div>
                  );
                })
              ) : (
                <div className="menu-block">
                  <div className="menu-heading">
                    <span>Shared menu</span>
                    <small>
                      {scoutPatrols.reduce(
                        (sum, patrol) =>
                          sum +
                          getMealServingCount(
                            outing,
                            meal.id,
                            patrol.id,
                            workspace.people,
                          ),
                        0,
                      )}{" "}
                      patrol servings
                    </small>
                  </div>
                  <label className="field-label">
                    Dish
                    <input
                      value={meal.menus[0]?.title ?? ""}
                      onChange={(event) =>
                        updateMenu(meal, null, "title", event.target.value)
                      }
                      placeholder="Menu name"
                    />
                  </label>
                  <label className="field-label">
                    Recipe / reference
                    <textarea
                      value={meal.menus[0]?.recipeNotes ?? ""}
                      onChange={(event) =>
                        updateMenu(
                          meal,
                          null,
                          "recipeNotes",
                          event.target.value,
                        )
                      }
                      placeholder="Recipe notes, book/page, or link"
                      rows={2}
                    />
                  </label>
                  <button
                    className="text-button split-menu-button"
                    type="button"
                    onClick={() =>
                      editMeal(meal.id, (current) => ({
                        ...current,
                        menus: scoutPatrols.map((patrol) => ({
                          patrolId: patrol.id,
                          title: current.menus[0]?.title ?? "",
                          recipeNotes: current.menus[0]?.recipeNotes ?? "",
                        })),
                      }))
                    }
                  >
                    Set a different menu by patrol
                  </button>
                </div>
              )}
            </div>
            <details className="meal-details">
              <summary>
                Meal attendance and patrol visitors <ChevronDown size={16} />
              </summary>
              <div className="meal-attendance-grid">
                <section>
                  <h3>Not attending this meal</h3>
                  <div className="check-list">
                    {workspace.people
                      .filter((person) =>
                        outing.attendeeIds.includes(person.id),
                      )
                      .map((person) => (
                        <label className="check-row" key={person.id}>
                          <input
                            type="checkbox"
                            checked={
                              meal.absentPersonIds?.includes(person.id) ?? false
                            }
                            onChange={(event) =>
                              toggleAbsence(
                                meal,
                                person.id,
                                event.target.checked,
                              )
                            }
                          />
                          <span>{person.name}</span>
                        </label>
                      ))}
                  </div>
                </section>
                {meal.service === "patrol-prepared" && (
                  <section>
                    <h3>Staff visits</h3>
                    <p className="helper-copy">
                      A person can visit one patrol per meal. Cooks stay with
                      the adult patrol. Mark other staff commitments separately
                      from meal attendance.
                    </p>
                    <div className="visit-availability">
                      <strong>Unavailable to visit a patrol</strong>
                      <div className="check-list">
                        {staff.map((person) => (
                          <label className="check-row" key={person.id}>
                            <input
                              type="checkbox"
                              checked={
                                meal.visitorUnavailablePersonIds?.includes(
                                  person.id,
                                ) ?? false
                              }
                              onChange={(event) =>
                                toggleVisitAvailability(
                                  meal,
                                  person.id,
                                  event.target.checked,
                                )
                              }
                            />
                            <span>{person.name}</span>
                          </label>
                        ))}
                      </div>
                    </div>
                    <div className="visitor-patrol-list">
                      {scoutPatrols.map((patrol) => {
                        const visitors =
                          meal.visitorAssignments[patrol.id] ?? [];
                        const cookIds = new Set(
                          outing.dutyAssignments
                            .filter(
                              (assignment) =>
                                assignment.mealId === meal.id &&
                                outing.dutyRoles.some(
                                  (role) =>
                                    role.id === assignment.roleId &&
                                    role.scope === "staff" &&
                                    /head cook|assistant cook/i.test(role.name),
                                ),
                            )
                            .map((assignment) => assignment.personId),
                        );
                        return (
                          <div className="visitor-patrol" key={patrol.id}>
                            <div className="menu-heading">
                              <strong>{patrol.name}</strong>
                              <span>
                                {visitors.length} / {outing.visitorTarget}
                              </span>
                            </div>
                            <div className="check-list">
                              {staff.map((person) => {
                                const unavailable =
                                  meal.absentPersonIds?.includes(person.id) ||
                                  meal.visitorUnavailablePersonIds?.includes(
                                    person.id,
                                  ) ||
                                  cookIds.has(person.id) ||
                                  Object.entries(meal.visitorAssignments).some(
                                    ([assignedPatrolId, ids]) =>
                                      assignedPatrolId !== patrol.id &&
                                      ids.includes(person.id),
                                  );
                                const assigned = visitors.includes(person.id);
                                const locked =
                                  meal.lockedVisitorAssignmentIds?.includes(
                                    `${patrol.id}:${person.id}`,
                                  ) ?? false;
                                return (
                                  <div
                                    className={`visitor-person ${unavailable && !assigned ? "is-disabled" : ""}`}
                                    key={person.id}
                                  >
                                    <label className="check-row">
                                      <input
                                        type="checkbox"
                                        checked={assigned}
                                        disabled={Boolean(
                                          unavailable && !assigned,
                                        )}
                                        onChange={(event) =>
                                          toggleVisitor(
                                            meal,
                                            patrol.id,
                                            person.id,
                                            event.target.checked,
                                          )
                                        }
                                      />
                                      <span>
                                        {person.name}
                                        {cookIds.has(person.id)
                                          ? " · cooking"
                                          : ""}
                                      </span>
                                    </label>
                                    <button
                                      className={`lock-item visitor-lock ${locked ? "locked" : ""}`}
                                      type="button"
                                      disabled={!assigned}
                                      aria-label={`${locked ? "Unlock" : "Lock"} ${person.name}'s ${patrol.name} visit`}
                                      title={
                                        locked ? "Unlock visit" : "Lock visit"
                                      }
                                      onClick={() =>
                                        toggleVisitorLock(
                                          meal,
                                          patrol.id,
                                          person.id,
                                        )
                                      }
                                    >
                                      {locked ? (
                                        <LockKeyhole size={13} />
                                      ) : (
                                        <UnlockKeyhole size={13} />
                                      )}
                                    </button>
                                  </div>
                                );
                              })}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </section>
                )}
              </div>
            </details>
          </article>
        ))}
      </div>
    </div>
  );
}

type DutiesProps = BaseProps & {
  onGenerate: () => void;
  onWorkspaceChange: (workspace: UnitWorkspace) => void;
};

export function DutiesPanel({
  workspace,
  outing,
  onOutingChange,
  onGenerate,
  onWorkspaceChange,
}: DutiesProps) {
  const [roleName, setRoleName] = useState("");
  const [roleScope, setRoleScope] = useState<DutyRole["scope"]>("patrol");
  const [roleCount, setRoleCount] = useState(1);
  const [saveAsReusableRole, setSaveAsReusableRole] = useState(false);
  const updateAssignment = (
    mealId: string,
    roleId: string,
    patrolId: string | null,
    slot: number,
    personId: string,
  ) => {
    const found = outing.dutyAssignments.find(
      (assignment) =>
        assignment.mealId === mealId &&
        assignment.roleId === roleId &&
        assignment.patrolId === patrolId &&
        (assignment.slot ?? 0) === slot,
    );
    const assignments = outing.dutyAssignments.filter(
      (assignment) => assignment !== found,
    );
    if (personId)
      assignments.push(
        found
          ? { ...found, personId, slot }
          : {
              id: crypto.randomUUID(),
              mealId,
              roleId,
              patrolId,
              personId,
              slot,
              locked: false,
            },
      );
    onOutingChange({ ...outing, dutyAssignments: assignments });
  };
  const toggleAssignmentLock = (id: string) =>
    onOutingChange({
      ...outing,
      dutyAssignments: outing.dutyAssignments.map((assignment) =>
        assignment.id === id
          ? { ...assignment, locked: !assignment.locked }
          : assignment,
      ),
    });
  const toggleSectionLock = (section: string) =>
    onOutingChange({
      ...outing,
      lockedSections: outing.lockedSections.includes(section)
        ? outing.lockedSections.filter((item) => item !== section)
        : [...outing.lockedSections, section],
    });
  const addRole = (event: FormEvent) => {
    event.preventDefault();
    const trimmed = roleName.trim();
    if (!trimmed) return;
    const role: DutyRole = {
      id: crypto.randomUUID(),
      name: trimmed,
      scope: roleScope,
      defaultPeopleCount: roleCount,
    };
    onOutingChange({
      ...outing,
      dutyRoles: [...outing.dutyRoles, role],
    });
    if (
      saveAsReusableRole &&
      !(workspace.dutyRoleTemplates ?? []).some(
        (item) =>
          item.name.toLocaleLowerCase() === trimmed.toLocaleLowerCase() &&
          item.scope === roleScope,
      )
    ) {
      onWorkspaceChange({
        ...workspace,
        dutyRoleTemplates: [...(workspace.dutyRoleTemplates ?? []), role],
      });
    }
    setRoleName("");
    setSaveAsReusableRole(false);
  };
  const staffPeople = workspace.people.filter(
    (person) =>
      STAFF_KINDS.has(person.kind) && outing.attendeeIds.includes(person.id),
  );
  const scoutPatrols = outing.patrols.filter(
    (patrol) => patrol.kind === "scout",
  );

  return (
    <div className="view-stack">
      <section className="section-panel duty-toolbar">
        <div>
          <p className="eyebrow">Balanced proposal</p>
          <h2>Give everyone a turn</h2>
          <p className="helper-copy">
            Suggestions spread duties, encourage new skills, and keep cooks with
            the adult patrol. Review and edit the roster directly.
          </p>
        </div>
        <button className="primary-button" type="button" onClick={onGenerate}>
          <WandSparkles size={17} /> Suggest assignments
        </button>
      </section>
      <div className="lock-controls">
        <button
          className="quiet-button"
          type="button"
          onClick={() => toggleSectionLock("staff-duties")}
        >
          {outing.lockedSections.includes("staff-duties") ? (
            <UnlockKeyhole size={15} />
          ) : (
            <LockKeyhole size={15} />
          )}{" "}
          {outing.lockedSections.includes("staff-duties")
            ? "Unlock staff duties"
            : "Lock staff duties"}
        </button>
        <button
          className="quiet-button"
          type="button"
          onClick={() => toggleSectionLock("patrol-duties")}
        >
          {outing.lockedSections.includes("patrol-duties") ? (
            <UnlockKeyhole size={15} />
          ) : (
            <LockKeyhole size={15} />
          )}{" "}
          {outing.lockedSections.includes("patrol-duties")
            ? "Unlock patrol duties"
            : "Lock patrol duties"}
        </button>
      </div>
      {outing.meals.map((meal) => (
        <details className="section-panel duty-meal" key={meal.id} open>
          <summary>
            <div>
              <p className="eyebrow">
                {displayDate(meal.day)} · {meal.time}
              </p>
              <h2>{meal.name}</h2>
            </div>
            <span className={`format-badge ${meal.service}`}>
              {meal.service === "troop-wide" ? "Troop-wide" : "Patrol-prepared"}
            </span>
            <ChevronDown size={16} />
          </summary>
          <div className="duty-group">
            <div className="duty-group-title">
              <h3>Staff duties</h3>
              <span>Rangers, Greybeards, SPL / ASPL</span>
            </div>
            {outing.dutyRoles
              .filter((role) => role.scope === "staff")
              .map((role) => {
                const assigned = outing.dutyAssignments.filter(
                  (assignment) =>
                    assignment.mealId === meal.id &&
                    assignment.roleId === role.id &&
                    assignment.patrolId === null,
                );
                return (
                  <div className="duty-row" key={role.id}>
                    <div className="duty-name">
                      <strong>{role.name}</strong>
                      <span>
                        {assigned.length} / {role.defaultPeopleCount} people
                      </span>
                    </div>
                    <div className="duty-slots">
                      {Array.from(
                        { length: role.defaultPeopleCount },
                        (_, slot) => {
                          const assignment = assigned.find(
                            (item) =>
                              (item.slot ?? assigned.indexOf(item)) === slot,
                          );
                          return (
                            <div className="duty-slot" key={slot}>
                              <select
                                value={assignment?.personId ?? ""}
                                onChange={(event) =>
                                  updateAssignment(
                                    meal.id,
                                    role.id,
                                    null,
                                    slot,
                                    event.target.value,
                                  )
                                }
                                aria-label={`${role.name}, staff member ${slot + 1}, ${meal.name}`}
                              >
                                <option value="">Choose person</option>
                                {staffPeople.map((person) => (
                                  <option key={person.id} value={person.id}>
                                    {person.name}
                                  </option>
                                ))}
                              </select>
                              {assignment && (
                                <button
                                  className={`lock-item ${assignment.locked ? "locked" : ""}`}
                                  type="button"
                                  aria-label={`${assignment.locked ? "Unlock" : "Lock"} ${assignment.personId}'s ${role.name} assignment`}
                                  title={
                                    assignment.locked
                                      ? "Unlock assignment"
                                      : "Lock assignment"
                                  }
                                  onClick={() =>
                                    toggleAssignmentLock(assignment.id)
                                  }
                                >
                                  {assignment.locked ? (
                                    <LockKeyhole size={15} />
                                  ) : (
                                    <UnlockKeyhole size={15} />
                                  )}
                                </button>
                              )}
                            </div>
                          );
                        },
                      )}
                    </div>
                  </div>
                );
              })}
          </div>
          {meal.service === "patrol-prepared" && (
            <div className="patrol-duty-grid">
              {scoutPatrols.map((patrol) => (
                <section className="patrol-duty-block" key={patrol.id}>
                  <div className="duty-group-title">
                    <h3>{patrol.name}</h3>
                    <span>{countAttendingInPatrol(outing, patrol)} Scouts</span>
                  </div>
                  {outing.dutyRoles
                    .filter((role) => role.scope === "patrol")
                    .map((role) => {
                      const requiredCount = getRequiredPeopleCount(
                        role,
                        patrol.id,
                      );
                      const assigned = outing.dutyAssignments.filter(
                        (assignment) =>
                          assignment.mealId === meal.id &&
                          assignment.roleId === role.id &&
                          assignment.patrolId === patrol.id,
                      );
                      const candidates = workspace.people.filter(
                        (person) =>
                          person.kind === "scout" &&
                          patrol.memberIds.includes(person.id) &&
                          outing.attendeeIds.includes(person.id) &&
                          !meal.absentPersonIds?.includes(person.id),
                      );
                      const updateRequiredCount = (count: number) =>
                        onOutingChange({
                          ...outing,
                          dutyRoles: outing.dutyRoles.map((item) =>
                            item.id === role.id
                              ? {
                                  ...item,
                                  peopleCountByPatrolId: {
                                    ...item.peopleCountByPatrolId,
                                    [patrol.id]: count,
                                  },
                                }
                              : item,
                          ),
                        });
                      return (
                        <div className="duty-row patrol-duty-row" key={role.id}>
                          <div className="duty-name">
                            <strong>{role.name}</strong>
                            <span>
                              {assigned.length} / {requiredCount} assigned
                            </span>
                          </div>
                          <label className="patrol-role-count">
                            <span>Needed</span>
                            <input
                              type="number"
                              min="0"
                              max="8"
                              value={requiredCount}
                              aria-label={`${role.name} people needed for ${patrol.name}`}
                              onChange={(event) =>
                                updateRequiredCount(Number(event.target.value))
                              }
                            />
                          </label>
                          <div className="duty-slots">
                            {Array.from(
                              { length: requiredCount },
                              (_, slot) => {
                                const assignment = assigned.find(
                                  (item) =>
                                    (item.slot ?? assigned.indexOf(item)) ===
                                    slot,
                                );
                                return (
                                  <div className="duty-slot" key={slot}>
                                    <select
                                      value={assignment?.personId ?? ""}
                                      onChange={(event) =>
                                        updateAssignment(
                                          meal.id,
                                          role.id,
                                          patrol.id,
                                          slot,
                                          event.target.value,
                                        )
                                      }
                                      aria-label={`${patrol.name} ${role.name}, Scout ${slot + 1}, ${meal.name}`}
                                    >
                                      <option value="">Choose Scout</option>
                                      {candidates.map((person) => (
                                        <option
                                          key={person.id}
                                          value={person.id}
                                        >
                                          {person.name}
                                        </option>
                                      ))}
                                    </select>
                                    {assignment && (
                                      <button
                                        className={`lock-item ${assignment.locked ? "locked" : ""}`}
                                        type="button"
                                        aria-label={`${assignment.locked ? "Unlock" : "Lock"} ${assignment.personId}'s ${role.name} assignment`}
                                        title={
                                          assignment.locked
                                            ? "Unlock assignment"
                                            : "Lock assignment"
                                        }
                                        onClick={() =>
                                          toggleAssignmentLock(assignment.id)
                                        }
                                      >
                                        {assignment.locked ? (
                                          <LockKeyhole size={15} />
                                        ) : (
                                          <UnlockKeyhole size={15} />
                                        )}
                                      </button>
                                    )}
                                  </div>
                                );
                              },
                            )}
                          </div>
                        </div>
                      );
                    })}
                </section>
              ))}
            </div>
          )}
        </details>
      ))}
      <section className="section-panel add-role-panel">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Camp-specific roles</p>
            <h2>Add a duty</h2>
          </div>
          <Plus size={18} />
        </div>
        <form className="inline-form" onSubmit={addRole}>
          <label className="field-label">
            Responsibility
            <input
              value={roleName}
              onChange={(event) => setRoleName(event.target.value)}
              placeholder="e.g. Water collection"
            />
          </label>
          <label className="field-label">
            Assigned to
            <select
              value={roleScope}
              onChange={(event) =>
                setRoleScope(event.target.value as DutyRole["scope"])
              }
            >
              <option value="patrol">Each Scout patrol</option>
              <option value="staff">Staff group</option>
            </select>
          </label>
          <label className="field-label count-field">
            People needed
            <input
              type="number"
              min="1"
              max="8"
              value={roleCount}
              onChange={(event) => setRoleCount(Number(event.target.value))}
            />
          </label>
          <label className="provided-toggle reusable-role-toggle">
            <input
              type="checkbox"
              checked={saveAsReusableRole}
              onChange={(event) => setSaveAsReusableRole(event.target.checked)}
            />
            <span>Save for future outings</span>
          </label>
          <button className="primary-button compact-button" type="submit">
            <Plus size={16} /> Add duty
          </button>
        </form>
      </section>
    </div>
  );
}

export function EquipmentPanel({
  workspace,
  outing,
  onOutingChange,
  onWorkspaceChange,
}: BaseProps & { onWorkspaceChange: (workspace: UnitWorkspace) => void }) {
  const [itemName, setItemName] = useState("");
  const [patrolId, setPatrolId] = useState("");
  const [provided, setProvided] = useState(false);
  const [assigneeId, setAssigneeId] = useState("");
  const [saveAsTemplate, setSaveAsTemplate] = useState(false);
  const addEquipment = (event: FormEvent) => {
    event.preventDefault();
    const name = itemName.trim();
    if (!name) return;
    const item: EquipmentItem = {
      id: crypto.randomUUID(),
      name,
      patrolId: patrolId || null,
      provided,
      assigneeId: provided ? null : assigneeId || null,
    };
    onOutingChange({ ...outing, equipment: [...outing.equipment, item] });
    if (
      saveAsTemplate &&
      !(workspace.equipmentTemplates ?? []).some(
        (template) =>
          template.name.toLocaleLowerCase() === name.toLocaleLowerCase() &&
          template.scope === (patrolId ? "patrol" : "troop"),
      )
    ) {
      const template: EquipmentTemplate = {
        id: crypto.randomUUID(),
        name,
        scope: patrolId ? "patrol" : "troop",
        provided,
      };
      onWorkspaceChange({
        ...workspace,
        equipmentTemplates: [...(workspace.equipmentTemplates ?? []), template],
      });
    }
    setItemName("");
    setAssigneeId("");
    setSaveAsTemplate(false);
  };
  const assignedPeople = workspace.people.filter((person) =>
    outing.attendeeIds.includes(person.id),
  );
  const assignedByPatrol = (item: EquipmentItem) =>
    item.assigneeId ??
    outing.patrols.find((patrol) => patrol.id === item.patrolId)
      ?.patrolLeaderId ??
    null;
  const applyTemplates = () => {
    const updated = applyEquipmentTemplates(
      outing,
      workspace.equipmentTemplates ?? [],
    );
    onOutingChange(updated);
  };

  return (
    <div className="view-stack">
      <section className="section-panel">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Shared camp gear</p>
            <h2>Equipment list</h2>
          </div>
          <span className="muted-count">No personal packing lists</span>
        </div>
        <p className="helper-copy">
          Record what the troop or patrols need. Provided gear needs no bringer;
          other items are assigned to a person. There is no separate “ready”
          status.
        </p>
        <form className="equipment-form" onSubmit={addEquipment}>
          <label className="field-label">
            Equipment
            <input
              value={itemName}
              onChange={(event) => setItemName(event.target.value)}
              placeholder="e.g. Dining fly"
            />
          </label>
          <label className="field-label">
            For
            <select
              value={patrolId}
              onChange={(event) => setPatrolId(event.target.value)}
            >
              <option value="">Troop-wide</option>
              {outing.patrols.map((patrol) => (
                <option key={patrol.id} value={patrol.id}>
                  {patrol.name}
                </option>
              ))}
            </select>
          </label>
          <label className="provided-toggle">
            <input
              type="checkbox"
              checked={provided}
              onChange={(event) => setProvided(event.target.checked)}
            />
            <span>Already provided</span>
          </label>
          {!provided && (
            <label className="field-label">
              Person responsible
              <select
                value={assigneeId}
                onChange={(event) => setAssigneeId(event.target.value)}
              >
                <option value="">Patrol leader default</option>
                {assignedPeople.map((person) => (
                  <option key={person.id} value={person.id}>
                    {person.name}
                  </option>
                ))}
              </select>
            </label>
          )}
          <label className="provided-toggle reusable-template-toggle">
            <input
              type="checkbox"
              checked={saveAsTemplate}
              onChange={(event) => setSaveAsTemplate(event.target.checked)}
            />
            <span>Save as reusable template</span>
          </label>
          <button className="primary-button compact-button" type="submit">
            <Plus size={16} /> Add item
          </button>
        </form>
      </section>
      {(workspace.equipmentTemplates ?? []).length > 0 && (
        <section className="section-panel template-panel">
          <div className="section-heading">
            <div>
              <p className="eyebrow">Unit checklist templates</p>
              <h2>Start from reusable gear</h2>
            </div>
            <button
              className="quiet-button"
              type="button"
              onClick={applyTemplates}
            >
              <Plus size={15} /> Apply missing items
            </button>
          </div>
          <div className="template-list">
            {workspace.equipmentTemplates?.map((template) => (
              <span className="member-chip" key={template.id}>
                {template.name}
                <small>
                  {template.scope === "patrol" ? "Each Scout patrol" : "Troop"}
                  {template.provided ? " · Provided" : ""}
                </small>
              </span>
            ))}
          </div>
        </section>
      )}
      <section className="section-panel equipment-list-panel">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Equipment responsibilities</p>
            <h2>Who’s bringing what?</h2>
          </div>
          <span className="muted-count">{outing.equipment.length} items</span>
        </div>
        <div className="equipment-list">
          {outing.equipment.map((item) => {
            const ownerId = assignedByPatrol(item);
            const owner = workspace.people.find(
              (person) => person.id === ownerId,
            );
            const patrol = outing.patrols.find(
              (group) => group.id === item.patrolId,
            );
            return (
              <div className="equipment-row" key={item.id}>
                <div className="equipment-icon">
                  <Check size={17} />
                </div>
                <div className="equipment-copy">
                  <strong>{item.name}</strong>
                  <span>{patrol?.name ?? "Troop equipment"}</span>
                </div>
                <label className="provided-state">
                  <input
                    type="checkbox"
                    checked={item.provided}
                    onChange={(event) =>
                      onOutingChange({
                        ...outing,
                        equipment: outing.equipment.map((gear) =>
                          gear.id === item.id
                            ? {
                                ...gear,
                                provided: event.target.checked,
                                assigneeId: event.target.checked
                                  ? null
                                  : gear.assigneeId,
                              }
                            : gear,
                        ),
                      })
                    }
                  />
                  Provided
                </label>
                <label className="field-label equipment-owner">
                  <span className="sr-only">
                    Person responsible for {item.name}
                  </span>
                  <select
                    value={item.assigneeId ?? ""}
                    disabled={item.provided}
                    onChange={(event) =>
                      onOutingChange({
                        ...outing,
                        equipment: outing.equipment.map((gear) =>
                          gear.id === item.id
                            ? {
                                ...gear,
                                assigneeId: event.target.value || null,
                              }
                            : gear,
                        ),
                      })
                    }
                  >
                    <option value="">
                      {owner
                        ? `${owner.name} (patrol leader)`
                        : "Assign a person"}
                    </option>
                    {assignedPeople.map((person) => (
                      <option key={person.id} value={person.id}>
                        {person.name}
                      </option>
                    ))}
                  </select>
                </label>
              </div>
            );
          })}
        </div>
      </section>
    </div>
  );
}

export function LatrinePanel({
  workspace,
  outing,
  onOutingChange,
  onGenerate,
}: BaseProps & { onGenerate: () => void }) {
  const patrols = outing.patrols.filter((patrol) => patrol.kind === "scout");
  const staff = workspace.people.filter(
    (person) =>
      (person.kind === "ranger" || person.kind === "adult") &&
      outing.attendeeIds.includes(person.id) &&
      !outing.dutyExemptPersonIds?.includes(person.id) &&
      !outing.eatingOnlyStaffIds?.includes(person.id),
  );
  const assignments = outing.latrineAssignments ?? [];
  const updateDay = (
    day: string,
    field: "patrolId" | "staffId",
    value: string,
  ) => {
    const existing = assignments.find((item) => item.day === day);
    const next = existing
      ? assignments.map((item) =>
          item.day === day ? { ...item, [field]: value || null } : item,
        )
      : [
          ...assignments,
          {
            day,
            patrolId: field === "patrolId" ? value || null : null,
            staffId: field === "staffId" ? value || null : null,
            locked: false,
          },
        ];
    onOutingChange({ ...outing, latrineAssignments: next });
  };
  const toggleLock = (day: string) =>
    onOutingChange({
      ...outing,
      latrineAssignments: assignments.map((item) =>
        item.day === day ? { ...item, locked: !item.locked } : item,
      ),
    });
  const toggleSectionLock = () =>
    onOutingChange({
      ...outing,
      lockedSections: outing.lockedSections.includes("latrine-duties")
        ? outing.lockedSections.filter((item) => item !== "latrine-duties")
        : [...outing.lockedSections, "latrine-duties"],
    });
  const [newDay, setNewDay] = useState("");

  return (
    <div className="view-stack">
      <section className="section-panel duty-toolbar">
        <div>
          <p className="eyebrow">Daily camp job</p>
          <h2>One patrol, one staff member</h2>
          <p className="helper-copy">
            Patrols rotate through the day. Any adult staff member or Ranger may
            be selected; the rota balances workload and randomizes ties.
          </p>
        </div>
        <button className="primary-button" type="button" onClick={onGenerate}>
          <WandSparkles size={17} /> Suggest rotation
        </button>
      </section>
      <div className="lock-controls">
        <button
          className="quiet-button"
          type="button"
          onClick={toggleSectionLock}
        >
          {outing.lockedSections.includes("latrine-duties") ? (
            <UnlockKeyhole size={15} />
          ) : (
            <LockKeyhole size={15} />
          )}
          {outing.lockedSections.includes("latrine-duties")
            ? "Unlock rotation"
            : "Lock rotation"}
        </button>
      </div>
      <section className="section-panel latrine-panel">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Daily assignments</p>
            <h2>Latrine duty</h2>
          </div>
          <Droplets size={18} />
        </div>
        {outing.latrineDays?.length ? (
          <div className="latrine-list">
            {outing.latrineDays.map((day) => {
              const assignment = assignments.find((item) => item.day === day);
              return (
                <div className="latrine-row" key={day}>
                  <strong>{day}</strong>
                  <label className="field-label">
                    <span className="sr-only">Scout patrol for {day}</span>
                    <select
                      value={assignment?.patrolId ?? ""}
                      onChange={(event) =>
                        updateDay(day, "patrolId", event.target.value)
                      }
                    >
                      <option value="">Choose patrol</option>
                      {patrols.map((patrol) => (
                        <option value={patrol.id} key={patrol.id}>
                          {patrol.name}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="field-label">
                    <span className="sr-only">Staff member for {day}</span>
                    <select
                      value={assignment?.staffId ?? ""}
                      onChange={(event) =>
                        updateDay(day, "staffId", event.target.value)
                      }
                    >
                      <option value="">Choose staff</option>
                      {staff.map((person) => (
                        <option value={person.id} key={person.id}>
                          {person.name} ·{" "}
                          {person.kind === "ranger" ? "Ranger" : "Greybeard"}
                        </option>
                      ))}
                    </select>
                  </label>
                  <button
                    className={`lock-item ${assignment?.locked ? "locked" : ""}`}
                    type="button"
                    aria-label={`${assignment?.locked ? "Unlock" : "Lock"} ${day} latrine assignment`}
                    onClick={() => toggleLock(day)}
                  >
                    {assignment?.locked ? (
                      <LockKeyhole size={15} />
                    ) : (
                      <UnlockKeyhole size={15} />
                    )}
                  </button>
                </div>
              );
            })}
          </div>
        ) : (
          <p className="empty-note">
            Add the camp days that need latrine duty.
          </p>
        )}
        <form
          className="inline-form add-latrine-day"
          onSubmit={(event) => {
            event.preventDefault();
            if (!newDay || outing.latrineDays?.includes(newDay)) return;
            onOutingChange({
              ...outing,
              latrineDays: [...(outing.latrineDays ?? []), newDay],
            });
            setNewDay("");
          }}
        >
          <label className="field-label">
            Add a day
            <select
              value={newDay}
              onChange={(event) => setNewDay(event.target.value)}
            >
              <option value="">Choose day</option>
              {[
                "Sunday",
                "Monday",
                "Tuesday",
                "Wednesday",
                "Thursday",
                "Friday",
                "Saturday",
              ]
                .filter((day) => !outing.latrineDays?.includes(day))
                .map((day) => (
                  <option key={day}>{day}</option>
                ))}
            </select>
          </label>
          <button className="quiet-button" type="submit">
            <Plus size={15} /> Add day
          </button>
        </form>
      </section>
    </div>
  );
}

type PlanProps = Omit<BaseProps, "onOutingChange"> & {
  issues: PlanningIssue[];
};

const PRINT_SECTIONS = [
  "details",
  "patrols",
  "attendance",
  "meals",
  "duties",
  "equipment",
  "open",
] as const;
type PrintSection = (typeof PRINT_SECTIONS)[number];
const PRINT_LABELS: Record<PrintSection, string> = {
  details: "Outing details",
  patrols: "Patrols",
  attendance: "Attendance",
  meals: "Meals & recipe notes",
  duties: "Duties",
  equipment: "Equipment",
  open: "Open items",
};

export function PlanPanel({ workspace, outing, issues }: PlanProps) {
  const [included, setIncluded] = useState<PrintSection[]>([...PRINT_SECTIONS]);
  const toggle = (section: PrintSection) =>
    setIncluded((current) =>
      current.includes(section)
        ? current.filter((item) => item !== section)
        : [...current, section],
    );
  const includes = (section: PrintSection) => included.includes(section);
  const personName = (id: string | null) =>
    id
      ? (workspace.people.find((person) => person.id === id)?.name ??
        "Unassigned")
      : "Unassigned";

  return (
    <div className="print-layout">
      <section className="section-panel export-controls">
        <div className="section-heading">
          <div>
            <p className="eyebrow">Portable camp plan</p>
            <h2>Choose what to include</h2>
          </div>
          <button
            type="button"
            className="primary-button"
            onClick={() => window.print()}
          >
            <Printer size={16} /> Print / Save PDF
          </button>
        </div>
        <div className="export-options">
          {PRINT_SECTIONS.map((section) => (
            <label className="check-row" key={section}>
              <input
                type="checkbox"
                checked={includes(section)}
                onChange={() => toggle(section)}
              />
              <span>{PRINT_LABELS[section]}</span>
            </label>
          ))}
        </div>
        <p className="helper-copy">
          Print or save a PDF before leaving service. The plan includes recipe
          notes entered here; external links may need internet access.
        </p>
      </section>
      <article className="print-preview" id="print-page">
        {includes("details") && (
          <header className="print-header">
            <div>
              <p className="eyebrow">{workspace.unitName}</p>
              <h1>{outing.name}</h1>
              <p>
                {outing.location || "Location to be decided"} ·{" "}
                {displayDate(outing.startsOn)} – {displayDate(outing.endsOn)}
              </p>
              {outing.description && <p>{outing.description}</p>}
            </div>
            <img src="/icons/outpost.svg" alt="Outpost" />
          </header>
        )}
        {includes("patrols") && (
          <section className="print-section">
            <h2>Camp patrols</h2>
            <div className="print-patrols">
              {outing.patrols.map((patrol) => (
                <div key={patrol.id}>
                  <h3>{patrol.name}</h3>
                  {patrol.patrolLeaderId && (
                    <p>
                      <strong>PL:</strong> {personName(patrol.patrolLeaderId)}
                      {patrol.assistantLeaderId
                        ? ` · APL: ${personName(patrol.assistantLeaderId)}`
                        : ""}
                    </p>
                  )}
                  <p>
                    {patrol.memberIds.map(personName).join(", ") ||
                      "No members assigned"}
                  </p>
                </div>
              ))}
            </div>
          </section>
        )}
        {includes("attendance") && (
          <section className="print-section">
            <h2>Attendance</h2>
            <p>
              {outing.attendeeIds.map(personName).join(", ") ||
                "No one selected yet"}
            </p>
          </section>
        )}
        {includes("meals") && (
          <section className="print-section">
            <h2>Meals</h2>
            {outing.meals.map((meal) => (
              <div className="print-meal" key={meal.id}>
                <div>
                  <strong>{meal.name}</strong>
                  <span>
                    {displayDate(meal.day)} · {meal.time} ·{" "}
                    {meal.service === "troop-wide"
                      ? "Troop-wide"
                      : "Patrol-prepared"}
                  </span>
                </div>
                {meal.menus.map((menu, index) => (
                  <div
                    className="print-menu"
                    key={`${meal.id}-${menu.patrolId ?? index}`}
                  >
                    <strong>
                      {menu.patrolId
                        ? outing.patrols.find(
                            (patrol) => patrol.id === menu.patrolId,
                          )?.name
                        : "Shared menu"}
                      : {menu.title || "Menu needed"}
                    </strong>
                    {menu.recipeNotes && <p>{menu.recipeNotes}</p>}
                  </div>
                ))}
                {meal.service === "patrol-prepared" &&
                  outing.patrols
                    .filter((patrol) => patrol.kind === "scout")
                    .map((patrol) => {
                      const visitors = meal.visitorAssignments[patrol.id] ?? [];
                      if (!visitors.length) return null;
                      return (
                        <p
                          className="print-visitors"
                          key={`${meal.id}-${patrol.id}`}
                        >
                          <strong>Visitors · {patrol.name}:</strong>{" "}
                          {visitors.map(personName).join(", ")}
                        </p>
                      );
                    })}
              </div>
            ))}
          </section>
        )}
        {includes("duties") && (
          <section className="print-section">
            <h2>Duties</h2>
            {outing.meals.map((meal) => (
              <div className="print-duty-meal" key={meal.id}>
                <h3>{meal.name}</h3>
                {outing.dutyRoles.flatMap((role) => {
                  const assignments = outing.dutyAssignments.filter(
                    (assignment) =>
                      assignment.mealId === meal.id &&
                      assignment.roleId === role.id,
                  );
                  if (role.scope === "staff") {
                    return assignments.length
                      ? [
                          <p key={role.id}>
                            <strong>{role.name} · Staff:</strong>{" "}
                            {assignments
                              .map((assignment) =>
                                personName(assignment.personId),
                              )
                              .join(", ")}
                          </p>,
                        ]
                      : [];
                  }
                  return outing.patrols
                    .filter((patrol) => patrol.kind === "scout")
                    .flatMap((patrol) => {
                      const patrolAssignments = assignments.filter(
                        (assignment) => assignment.patrolId === patrol.id,
                      );
                      return patrolAssignments.length
                        ? [
                            <p key={`${role.id}-${patrol.id}`}>
                              <strong>
                                {role.name} · {patrol.name}:
                              </strong>{" "}
                              {patrolAssignments
                                .map((assignment) =>
                                  personName(assignment.personId),
                                )
                                .join(", ")}
                            </p>,
                          ]
                        : [];
                    });
                })}
              </div>
            ))}
            {(outing.latrineDays ?? []).length > 0 && (
              <div className="print-duty-meal">
                <h3>Daily latrine duty</h3>
                {outing.latrineDays?.map((day) => {
                  const assignment = outing.latrineAssignments?.find(
                    (item) => item.day === day,
                  );
                  const patrolName =
                    outing.patrols.find(
                      (patrol) => patrol.id === assignment?.patrolId,
                    )?.name ?? "Patrol unassigned";
                  return (
                    <p key={day}>
                      <strong>{day}:</strong> {patrolName} ·{" "}
                      {personName(assignment?.staffId ?? null)}
                    </p>
                  );
                })}
              </div>
            )}
          </section>
        )}
        {includes("equipment") && (
          <section className="print-section">
            <h2>Shared equipment</h2>
            {outing.equipment.map((item) => (
              <p key={item.id}>
                <strong>{item.name}</strong> ·{" "}
                {item.provided
                  ? "Provided by troop"
                  : item.assigneeId
                    ? personName(item.assigneeId)
                    : "Patrol leader to assign"}
              </p>
            ))}
          </section>
        )}
        {includes("open") && (
          <section className="print-section">
            <h2>Still to decide</h2>
            {issues.length ? (
              <ul>
                {issues.slice(0, 30).map((issue) => (
                  <li key={issue.id}>
                    {issue.title} — {issue.detail}
                  </li>
                ))}
              </ul>
            ) : (
              <p>No open planning items.</p>
            )}
          </section>
        )}
        <footer className="print-footer">
          Outpost · Scout-led camp planning · This plan supplements, and does
          not replace, official safety and permission processes.
        </footer>
      </article>
    </div>
  );
}
