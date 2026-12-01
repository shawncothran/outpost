import type { Outing, UnitWorkspace } from "./model";

export function createEmptyOuting(): Outing {
  return {
    id: crypto.randomUUID(),
    name: "New outing",
    location: "",
    startsOn: "",
    endsOn: "",
    attendeeIds: [],
    patrols: [],
    meals: [],
    dutyRoles: [],
    dutyAssignments: [],
    equipment: [],
    latrineDays: [],
    latrineAssignments: [],
    lockedSections: [],
    visitorTarget: 2,
  };
}

export function createEmptyWorkspace(unitName: string): UnitWorkspace {
  const outing = createEmptyOuting();
  return {
    unitName,
    dataOrigin: "remote",
    people: [],
    outings: [outing],
    activeOutingId: outing.id,
  };
}
