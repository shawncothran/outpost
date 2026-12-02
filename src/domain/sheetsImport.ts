import { parse } from "papaparse";
import type {
  CampPatrol,
  DutyRole,
  Meal,
  Outing,
  Person,
  UnitWorkspace,
} from "./model";

type SheetColumn =
  | "meals"
  | "staff roles"
  | "scout roles"
  | "latrine days"
  | "excluded staff"
  | "eating only staff"
  | "patrol names";

function splitRows(value: string) {
  return parse<string[]>(value, { skipEmptyLines: "greedy" })
    .data.map((row) => row.map((cell) => cell.trim()))
    .filter((row) => row.some(Boolean));
}

function normalize(value: string) {
  return value.trim().replace(/\s+/g, " ").toLocaleLowerCase();
}

function makeId(prefix: string, value: string) {
  const slug = value
    .toLocaleLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-|-$/g, "");
  return `${prefix}-${slug || crypto.randomUUID()}`;
}

function readReferenceData(text: string): Map<SheetColumn, string[]> {
  const rows = splitRows(text);
  const columns = new Map<SheetColumn, string[]>();
  const headers: Record<string, SheetColumn> = {
    meals: "meals",
    "staff roles": "staff roles",
    "scout roles": "scout roles",
    "latrine days": "latrine days",
    "excluded staff": "excluded staff",
    "eating only staff": "eating only staff",
    "patrol names": "patrol names",
  };
  for (const [index, rawHeader] of (rows[0] ?? []).entries()) {
    const header = headers[normalize(rawHeader)];
    if (!header) continue;
    columns.set(
      header,
      rows
        .slice(1)
        .map((row) => row[index] ?? "")
        .filter(Boolean),
    );
  }
  return columns;
}

function campDate(dayName: string, startDate: string) {
  const start = new Date(`${startDate}T12:00:00Z`);
  const wantedDay = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
  ].findIndex((day) => day.toLocaleLowerCase() === dayName.toLocaleLowerCase());
  for (let offset = 0; offset < 8; offset += 1) {
    const day = new Date(start);
    day.setUTCDate(start.getUTCDate() + offset);
    if (day.getUTCDay() === wantedDay) return day.toISOString().slice(0, 10);
  }
  return startDate;
}

function mealTime(name: string) {
  const normalized = name.toLocaleLowerCase();
  if (normalized.includes("breakfast")) return "08:00";
  if (normalized.includes("lunch")) return "12:30";
  return "18:30";
}

function makeDutyRole(name: string, scope: DutyRole["scope"]): DutyRole {
  const id = `${scope}-${makeId("role", name)}`;
  const isAssistant = /assistant|asst\.?/i.test(name);
  return {
    id,
    name,
    scope,
    defaultPeopleCount: scope === "staff" && isAssistant ? 2 : 1,
  };
}

export type SheetImportInput = {
  staffRoster: string;
  patrolRoster: string;
  referenceData: string;
  unitName?: string;
};

export type SheetImportResult = {
  workspace: UnitWorkspace;
  warnings: string[];
};

export function importSpreadsheetSnapshot(
  input: SheetImportInput,
): SheetImportResult {
  const staffRows = splitRows(input.staffRoster);
  const patrolRows = splitRows(input.patrolRoster);
  const references = readReferenceData(input.referenceData);
  const peopleByIdentity = new Map<string, Person>();
  const ensurePerson = (name: string, kind: Person["kind"]) => {
    const normalized = normalize(name);
    if (!normalized) return undefined;
    const identity = `${kind}:${normalized}`;
    const current = peopleByIdentity.get(identity);
    if (current) return current;
    const person: Person = { id: makeId(kind, name), name: name.trim(), kind };
    peopleByIdentity.set(identity, person);
    return person;
  };

  for (const row of staffRows.slice(1)) {
    const staffName = row[0];
    if (!staffName) continue;
    const staff = ensurePerson(staffName, "adult");
    if (!staff) continue;
    const children = (row[1] ?? "")
      .split(/[,;]+/)
      .map((name) => name.trim())
      .filter(Boolean);
    for (const childName of children) {
      const child = ensurePerson(childName, "scout");
      if (child)
        child.guardianIds = [
          ...new Set([...(child.guardianIds ?? []), staff.id]),
        ];
    }
  }

  const header = patrolRows[0] ?? [];
  const patrolHeaders = header.slice(1).filter(Boolean);
  const memberships = new Map<string, Set<string>>(
    patrolHeaders.map((name) => [normalize(name), new Set()]),
  );
  let youthLeaderIndex = 0;
  for (const row of patrolRows.slice(1)) {
    const leaderName = row[0];
    if (leaderName && normalize(header[0] ?? "").includes("spl")) {
      const role = youthLeaderIndex === 0 ? "SPL" : "ASPL";
      const leader = ensurePerson(leaderName, "youth-leader");
      if (leader) leader.leadershipRole = role;
      youthLeaderIndex += 1;
    }
    for (const [index, patrolName] of patrolHeaders.entries()) {
      const scoutName = row[index + 1];
      if (!scoutName) continue;
      const scout = ensurePerson(scoutName, "scout");
      if (scout) memberships.get(normalize(patrolName))?.add(scout.id);
    }
  }

  const referencePatrolNames = references.get("patrol names") ?? [];
  const chosenPatrolNames = patrolHeaders.length
    ? patrolHeaders
    : referencePatrolNames;
  const scoutPatrols: CampPatrol[] = chosenPatrolNames.map((name) => ({
    id: makeId("patrol", name),
    name,
    kind: "scout",
    memberIds: [...(memberships.get(normalize(name)) ?? [])],
  }));
  const adults = [...peopleByIdentity.values()].filter(
    (person) => person.kind === "adult",
  );
  const patrols: CampPatrol[] = [
    ...scoutPatrols,
    { id: "greybeards", name: "Greybeards", kind: "greybeards", memberIds: [] },
  ];

  const startDate = "2027-06-13";
  const mealsByName = new Map<string, Meal>();
  const addMeal = (name: string, service: Meal["service"]) => {
    const key = normalize(name);
    if (mealsByName.has(key)) return;
    const day = name.split(/\s+/)[0];
    const id = makeId("meal", name);
    mealsByName.set(key, {
      id,
      name,
      day: campDate(day, startDate),
      time: mealTime(name),
      service,
      menus: [{ patrolId: null, title: "", recipeNotes: "" }],
      visitorAssignments: {},
      absentPersonIds: [],
    });
  };
  for (const name of references.get("meals") ?? []) {
    const lower = name.toLocaleLowerCase();
    const service =
      lower.includes("lunch") || lower === "wednesday dinner"
        ? "troop-wide"
        : "patrol-prepared";
    addMeal(name, service);
  }
  addMeal("Wednesday Dinner", "troop-wide");
  for (const day of ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"])
    addMeal(`${day} Lunch`, "troop-wide");
  const meals = [...mealsByName.values()]
    .sort((left, right) =>
      `${left.day}${left.time}`.localeCompare(`${right.day}${right.time}`),
    )
    .map((meal, index) => ({ ...meal, id: `outpost-2027-meal-${index + 1}` }));
  const staffRoles = (references.get("staff roles") ?? []).map((name) =>
    makeDutyRole(name, "staff"),
  );
  const scoutRoles = (references.get("scout roles") ?? []).map((name) =>
    makeDutyRole(name, "patrol"),
  );
  const excludedNames = new Set(
    (references.get("excluded staff") ?? []).map(normalize),
  );
  const eatingOnlyNames = new Set(
    (references.get("eating only staff") ?? []).map(normalize),
  );
  const dutyExemptPersonIds = adults
    .filter((person) => excludedNames.has(normalize(person.name)))
    .map((person) => person.id);
  const eatingOnlyStaffIds = adults
    .filter((person) => eatingOnlyNames.has(normalize(person.name)))
    .map((person) => person.id);
  const allPeople = [...peopleByIdentity.values()].sort((left, right) =>
    left.name.localeCompare(right.name),
  );
  const outing: Outing = {
    id: "outpost-2027-import",
    name: "Outpost Camp 2027",
    description:
      "Imported from a prior Outpost roster. Confirm current staff, Rangers, patrol membership, dates, and attendance before using this plan.",
    location: "Rock Island · confirm",
    startsOn: startDate,
    endsOn: "2027-06-19",
    attendeeIds: allPeople.map((person) => person.id),
    patrols,
    meals,
    dutyRoles: [...staffRoles, ...scoutRoles],
    dutyAssignments: [],
    equipment: [],
    latrineDays: references.get("latrine days") ?? [],
    latrineAssignments: [],
    dutyExemptPersonIds,
    eatingOnlyStaffIds,
    lockedSections: [],
    visitorTarget: 2,
  };
  const workspace: UnitWorkspace = {
    unitName: input.unitName?.trim() || "Troop 55",
    dataOrigin: "local-import",
    people: allPeople,
    dutyRoleTemplates: [...staffRoles, ...scoutRoles],
    equipmentTemplates: [],
    outings: [outing],
    activeOutingId: outing.id,
  };

  return {
    workspace,
    warnings: [
      "The sheet does not identify Greybeard or Ranger patrol membership. Adults remain separate until you organize those camp groups.",
      "Imported people are checked as attending for convenience. Confirm who is actually coming before generating assignments.",
      "Dates are placeholders for 2027. Confirm Outpost dates and location before sharing the plan.",
    ],
  };
}
