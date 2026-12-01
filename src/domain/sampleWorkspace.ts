import type { CampPatrol, Meal, Outing, Person, UnitWorkspace } from "./model";

const scoutNames = Array.from(
  { length: 30 },
  (_, index) => `Scout ${String(index + 1).padStart(2, "0")}`,
);
const adultNames = Array.from(
  { length: 15 },
  (_, index) => `Adult ${String(index + 1).padStart(2, "0")}`,
);

function samplePeople(): Person[] {
  const scouts = scoutNames.map((name, index) => ({
    id: `scout-${index + 1}`,
    name,
    kind: "scout" as const,
    guardianIds: index % 4 === 0 ? [`adult-${index + 1}`] : [],
  }));
  const adults = adultNames.map((name, index) => ({
    id: `adult-${index + 1}`,
    name,
    kind: "adult" as const,
  }));
  return [
    ...scouts,
    {
      id: "spl",
      name: "SPL (sample)",
      kind: "youth-leader",
      leadershipRole: "SPL",
    },
    {
      id: "aspl",
      name: "ASPL (sample)",
      kind: "youth-leader",
      leadershipRole: "ASPL",
    },
    ...adults,
    { id: "ranger-1", name: "Ranger 01", kind: "ranger" },
    { id: "ranger-2", name: "Ranger 02", kind: "ranger" },
  ];
}

const outpostMealRows = [
  ["Sunday dinner", "2027-06-13", "18:30", "patrol-prepared"],
  ["Monday breakfast", "2027-06-14", "08:00", "patrol-prepared"],
  ["Monday lunch", "2027-06-14", "12:30", "troop-wide"],
  ["Monday dinner", "2027-06-14", "18:30", "patrol-prepared"],
  ["Tuesday breakfast", "2027-06-15", "08:00", "patrol-prepared"],
  ["Tuesday lunch", "2027-06-15", "12:30", "troop-wide"],
  ["Tuesday dinner", "2027-06-15", "18:30", "patrol-prepared"],
  ["Wednesday breakfast", "2027-06-16", "08:00", "patrol-prepared"],
  ["Wednesday lunch", "2027-06-16", "12:30", "troop-wide"],
  ["Wednesday dinner", "2027-06-16", "18:30", "troop-wide"],
  ["Thursday breakfast", "2027-06-17", "08:00", "patrol-prepared"],
  ["Thursday lunch", "2027-06-17", "12:30", "troop-wide"],
  ["Thursday dinner", "2027-06-17", "18:30", "patrol-prepared"],
  ["Friday breakfast", "2027-06-18", "08:00", "patrol-prepared"],
  ["Friday lunch", "2027-06-18", "12:30", "troop-wide"],
  ["Friday dinner", "2027-06-18", "18:30", "patrol-prepared"],
] as const;

function makeMeal(
  name: string,
  day: string,
  time: string,
  service: Meal["service"],
  id: string,
  menus: Meal["menus"],
): Meal {
  return {
    id,
    name,
    day,
    time,
    service,
    menus,
    visitorAssignments: {},
    absentPersonIds: [],
  };
}

function makeOutpostOuting(): Outing {
  const patrolNames = [
    "Coyote",
    "Shadow Phoenix",
    "Grizzly",
    "Longhorn",
    "Cherokee",
  ];
  const patrols: CampPatrol[] = patrolNames.map((name, patrolIndex) => {
    const memberIds = [1, 2, 3, 4, 5, 6].map(
      (number) => `scout-${patrolIndex * 6 + number}`,
    );
    return {
      id: `outpost-${patrolIndex + 1}`,
      name,
      kind: "scout" as const,
      memberIds,
      patrolLeaderId: memberIds[0],
      assistantLeaderId: memberIds[1],
    };
  });
  patrols.push({
    id: "outpost-greybeards",
    name: "Greybeards",
    kind: "greybeards",
    memberIds: adultNames.map((_, index) => `adult-${index + 1}`),
  });
  patrols.push({
    id: "outpost-rangers",
    name: "Rangers",
    kind: "rangers",
    memberIds: ["ranger-1", "ranger-2"],
  });
  const meals: Meal[] = outpostMealRows.map(
    ([name, day, time, service], index) =>
      makeMeal(name, day, time, service, `outpost-meal-${index + 1}`, [
        {
          patrolId: null,
          title: index === 0 ? "Quartermaster menu" : "",
          recipeNotes:
            index === 0
              ? "Common menu and recipe supplied by the quartermasters."
              : "",
        },
      ]),
  );
  return {
    id: "outpost-2027",
    name: "Outpost Camp 2027",
    description:
      "Sample only. Dates are placeholders. Five Scout patrols, Greybeards and Rangers, shared quartermaster menus, troop-wide lunches and Wednesday dinner, plus staff patrol visits.",
    location: "Rock Island · confirm",
    startsOn: "2027-06-13",
    endsOn: "2027-06-19",
    attendeeIds: [
      ...scoutNames.map((_, index) => `scout-${index + 1}`),
      "spl",
      "aspl",
      ...adultNames.map((_, index) => `adult-${index + 1}`),
      "ranger-1",
      "ranger-2",
    ],
    patrols,
    meals,
    dutyRoles: [
      {
        id: "head-cook",
        name: "Head cook",
        scope: "staff",
        defaultPeopleCount: 1,
      },
      {
        id: "assistant-cook",
        name: "Asst. cook",
        scope: "staff",
        defaultPeopleCount: 2,
      },
      {
        id: "fire-water",
        name: "Fire / water man",
        scope: "staff",
        defaultPeopleCount: 1,
      },
      {
        id: "dishwasher",
        name: "Dishwasher",
        scope: "staff",
        defaultPeopleCount: 1,
      },
      {
        id: "assistant-dishwasher",
        name: "Asst. dishwasher",
        scope: "staff",
        defaultPeopleCount: 2,
      },
      {
        id: "patrol-cook",
        name: "Cook",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "patrol-fire",
        name: "Fire builder",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "patrol-water",
        name: "Water man",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "patrol-dishwasher",
        name: "Dishwasher",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "patrol-assistant-dishwasher",
        name: "Asst. dishwasher",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
    ],
    dutyAssignments: [],
    equipment: [
      ...patrols
        .filter((patrol) => patrol.kind === "scout")
        .map((patrol) => ({
          id: `outpost-chuckbox-${patrol.id}`,
          name: "Chuck box",
          patrolId: patrol.id,
          provided: true,
          assigneeId: null,
        })),
      {
        id: "outpost-lanterns",
        name: "Camp lanterns",
        patrolId: null,
        provided: true,
        assigneeId: null,
      },
      {
        id: "outpost-dining-fly",
        name: "Dining fly",
        patrolId: "outpost-1",
        provided: false,
        assigneeId: null,
      },
    ],
    latrineDays: ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"],
    latrineAssignments: [],
    lockedSections: [],
    visitorTarget: 2,
  };
}

function makeBackpackerOuting(): Outing {
  const northMembers = ["scout-1", "scout-2", "scout-3", "scout-4"];
  const southMembers = ["scout-5", "scout-6", "scout-7", "scout-8"];
  const patrols = [
    {
      id: "north-loop",
      name: "North Loop",
      kind: "scout" as const,
      memberIds: northMembers,
      patrolLeaderId: northMembers[0],
      assistantLeaderId: northMembers[1],
    },
    {
      id: "south-loop",
      name: "South Loop",
      kind: "scout" as const,
      memberIds: southMembers,
      patrolLeaderId: southMembers[0],
      assistantLeaderId: southMembers[1],
    },
    {
      id: "backpack-greybeards",
      name: "Greybeards",
      kind: "greybeards" as const,
      memberIds: ["adult-1", "adult-2"],
    },
  ];
  const meals: Meal[] = [
    makeMeal(
      "Friday dinner",
      "2027-10-08",
      "18:00",
      "patrol-prepared",
      "backpack-meal-1",
      [
        {
          patrolId: "north-loop",
          title: "Foil-packet dinner",
          recipeNotes: "Each patrol plans and carries its own ingredients.",
        },
        { patrolId: "south-loop", title: "One-pot pasta", recipeNotes: "" },
      ],
    ),
    makeMeal(
      "Saturday breakfast",
      "2027-10-09",
      "07:30",
      "patrol-prepared",
      "backpack-meal-2",
      [
        {
          patrolId: "north-loop",
          title: "Oats and dried fruit",
          recipeNotes: "",
        },
        {
          patrolId: "south-loop",
          title: "Granola and hot cocoa",
          recipeNotes: "",
        },
      ],
    ),
    makeMeal(
      "Saturday trail lunch",
      "2027-10-09",
      "12:00",
      "patrol-prepared",
      "backpack-meal-3",
      [
        {
          patrolId: "north-loop",
          title: "Pita and trail mix",
          recipeNotes: "No stove needed.",
        },
        {
          patrolId: "south-loop",
          title: "Tortillas and fruit",
          recipeNotes: "No stove needed.",
        },
      ],
    ),
    makeMeal(
      "Saturday dinner",
      "2027-10-09",
      "18:00",
      "patrol-prepared",
      "backpack-meal-4",
      [
        { patrolId: "north-loop", title: "Couscous bowls", recipeNotes: "" },
        { patrolId: "south-loop", title: "Dehydrated stew", recipeNotes: "" },
      ],
    ),
    makeMeal(
      "Sunday breakfast",
      "2027-10-10",
      "07:30",
      "patrol-prepared",
      "backpack-meal-5",
      [
        { patrolId: "north-loop", title: "Breakfast bars", recipeNotes: "" },
        { patrolId: "south-loop", title: "Instant oatmeal", recipeNotes: "" },
      ],
    ),
  ];
  return {
    id: "backpacker-weekend",
    name: "Backpacker Weekend",
    description:
      "Sample only. Two camp patrols with separate menus at every meal; patrols handle their own cooking and ingredients.",
    location: "Sample trail · choose location",
    startsOn: "2027-10-08",
    endsOn: "2027-10-10",
    attendeeIds: [...northMembers, ...southMembers, "adult-1", "adult-2"],
    patrols,
    meals,
    dutyRoles: [
      {
        id: "stove-crew",
        name: "Stove crew",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "water-check",
        name: "Water check",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "cleanup",
        name: "Cleanup",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
    ],
    dutyAssignments: [],
    equipment: [
      {
        id: "backpacker-filter",
        name: "Water filter",
        patrolId: null,
        provided: true,
        assigneeId: null,
      },
      {
        id: "backpacker-north-stove",
        name: "Backpacking stove",
        patrolId: "north-loop",
        provided: false,
        assigneeId: "scout-3",
      },
      {
        id: "backpacker-south-stove",
        name: "Backpacking stove",
        patrolId: "south-loop",
        provided: false,
        assigneeId: "scout-7",
      },
      {
        id: "backpacker-first-aid",
        name: "First-aid kit",
        patrolId: null,
        provided: false,
        assigneeId: "adult-1",
      },
    ],
    latrineDays: ["Saturday"],
    latrineAssignments: [],
    lockedSections: [],
    visitorTarget: 0,
  };
}

export function createSampleWorkspace(): UnitWorkspace {
  return {
    unitName: "Troop 55 · sample data",
    dataOrigin: "sample",
    people: samplePeople(),
    dutyRoleTemplates: [
      {
        id: "head-cook",
        name: "Head cook",
        scope: "staff",
        defaultPeopleCount: 1,
      },
      {
        id: "assistant-cook",
        name: "Asst. cook",
        scope: "staff",
        defaultPeopleCount: 2,
      },
      {
        id: "fire-water",
        name: "Fire / water man",
        scope: "staff",
        defaultPeopleCount: 1,
      },
      {
        id: "dishwasher",
        name: "Dishwasher",
        scope: "staff",
        defaultPeopleCount: 1,
      },
      {
        id: "assistant-dishwasher",
        name: "Asst. dishwasher",
        scope: "staff",
        defaultPeopleCount: 2,
      },
      {
        id: "patrol-cook",
        name: "Cook",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "patrol-fire",
        name: "Fire builder",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "patrol-water",
        name: "Water man",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "patrol-dishwasher",
        name: "Dishwasher",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
      {
        id: "patrol-assistant-dishwasher",
        name: "Asst. dishwasher",
        scope: "patrol",
        defaultPeopleCount: 1,
      },
    ],
    equipmentTemplates: [
      {
        id: "template-chuck-box",
        name: "Chuck box",
        scope: "patrol",
        provided: true,
      },
      {
        id: "template-dining-fly",
        name: "Dining fly",
        scope: "patrol",
        provided: false,
      },
      {
        id: "template-lanterns",
        name: "Camp lanterns",
        scope: "troop",
        provided: true,
      },
    ],
    outings: [makeOutpostOuting(), makeBackpackerOuting()],
    activeOutingId: "outpost-2027",
  };
}
