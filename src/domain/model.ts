export type PersonKind = "scout" | "adult" | "ranger" | "youth-leader";

export type Person = {
  id: string;
  name: string;
  kind: PersonKind;
  guardianIds?: string[];
  leadershipRole?: "SPL" | "ASPL";
};

export type CampPatrolKind = "scout" | "greybeards" | "rangers";

export type CampPatrol = {
  id: string;
  name: string;
  kind: CampPatrolKind;
  memberIds: string[];
  patrolLeaderId?: string;
  assistantLeaderId?: string;
};

export type Menu = {
  patrolId: string | null;
  title: string;
  recipeNotes: string;
};

export type Meal = {
  id: string;
  name: string;
  day: string;
  time: string;
  service: "troop-wide" | "patrol-prepared";
  menus: Menu[];
  visitorAssignments: Record<string, string[]>;
  absentPersonIds?: string[];
  visitorUnavailablePersonIds?: string[];
  lockedVisitorAssignmentIds?: string[];
};

export type DutyRole = {
  id: string;
  name: string;
  scope: "staff" | "patrol";
  defaultPeopleCount: number;
  peopleCountByPatrolId?: Record<string, number>;
};

export type DutyAssignment = {
  id: string;
  mealId: string;
  roleId: string;
  personId: string | null;
  patrolId: string | null;
  slot?: number;
  locked: boolean;
};

export type EquipmentItem = {
  id: string;
  name: string;
  patrolId: string | null;
  provided: boolean;
  assigneeId: string | null;
};

export type EquipmentTemplate = {
  id: string;
  name: string;
  scope: "troop" | "patrol";
  provided: boolean;
};

export type LatrineAssignment = {
  day: string;
  patrolId: string | null;
  staffId: string | null;
  locked: boolean;
};

export type Outing = {
  id: string;
  name: string;
  description?: string;
  location: string;
  startsOn: string;
  endsOn: string;
  attendeeIds: string[];
  patrols: CampPatrol[];
  meals: Meal[];
  dutyRoles: DutyRole[];
  dutyAssignments: DutyAssignment[];
  equipment: EquipmentItem[];
  latrineDays?: string[];
  latrineAssignments?: LatrineAssignment[];
  dutyExemptPersonIds?: string[];
  eatingOnlyStaffIds?: string[];
  lockedSections: string[];
  visitorTarget: number;
};

export type UnitWorkspace = {
  unitName: string;
  dataOrigin?: "sample" | "local-import" | "remote";
  people: Person[];
  dutyRoleTemplates?: DutyRole[];
  equipmentTemplates?: EquipmentTemplate[];
  outings: Outing[];
  activeOutingId: string;
};

export type PlanningIssue = {
  id: string;
  section: "people" | "patrols" | "meals" | "duties" | "equipment";
  title: string;
  detail: string;
};
