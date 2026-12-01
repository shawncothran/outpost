import type { Outing, Person, PlanningIssue, UnitWorkspace } from "./model";

export function getRequiredPeopleCount(
  role: Outing["dutyRoles"][number],
  patrolId: string | null,
) {
  return patrolId
    ? (role.peopleCountByPatrolId?.[patrolId] ?? role.defaultPeopleCount)
    : role.defaultPeopleCount;
}

export function getMealServingCount(
  outing: Outing,
  mealId: string,
  patrolId: string,
  people: Person[],
): number {
  const patrol = outing.patrols.find((item) => item.id === patrolId);
  const meal = outing.meals.find((item) => item.id === mealId);
  if (!patrol || !meal) return 0;

  const membersEatingWithPatrol = patrol.memberIds.filter(
    (personId) =>
      outing.attendeeIds.includes(personId) &&
      !meal.absentPersonIds?.includes(personId),
  );
  const staffVisitors = (meal.visitorAssignments[patrolId] ?? []).filter(
    (personId) => !meal.absentPersonIds?.includes(personId),
  );
  const sharedVisitors = (meal.visitorAssignments.shared ?? []).filter(
    (personId) => !meal.absentPersonIds?.includes(personId),
  );
  const uniquePeople = new Set([
    ...membersEatingWithPatrol,
    ...staffVisitors,
    ...sharedVisitors,
  ]);
  return [...uniquePeople].filter(
    (personId) =>
      outing.attendeeIds.includes(personId) &&
      people.some((person) => person.id === personId),
  ).length;
}

export function getRecommendedVisitorTarget(outing: Outing, people: Person[]) {
  const patrolCount = outing.patrols.filter(
    (patrol) => patrol.kind === "scout",
  ).length;
  if (!patrolCount) return 0;
  const unavailableStaff = new Set([
    ...(outing.excludedStaffIds ?? []),
    ...(outing.eatingOnlyStaffIds ?? []),
  ]);
  const preparedMeals = outing.meals.filter(
    (meal) => meal.service === "patrol-prepared",
  );
  if (!preparedMeals.length) return 0;

  const recommendations = preparedMeals.map((meal) => {
    const possibleVisitors = people.filter(
      (person) =>
        ["adult", "ranger", "youth-leader"].includes(person.kind) &&
        outing.attendeeIds.includes(person.id) &&
        !unavailableStaff.has(person.id) &&
        !meal.absentPersonIds?.includes(person.id) &&
        !meal.visitorUnavailablePersonIds?.includes(person.id),
    ).length;
    const cookingRoles = outing.dutyRoles.filter(
      (role) =>
        role.scope === "staff" &&
        /head cook|assistant cook|asst\.? cook/i.test(role.name),
    );
    const cookingCapacity = cookingRoles.reduce((total, role) => {
      const assigned = outing.dutyAssignments.filter(
        (assignment) =>
          assignment.mealId === meal.id &&
          assignment.roleId === role.id &&
          assignment.personId,
      ).length;
      return total + Math.max(role.defaultPeopleCount, assigned);
    }, 0);
    return Math.max(
      0,
      Math.floor((possibleVisitors - cookingCapacity) / patrolCount),
    );
  });

  return Math.min(3, Math.min(...recommendations));
}

export function getPlanningIssues(
  workspace: UnitWorkspace,
  outing: Outing,
): PlanningIssue[] {
  const issues: PlanningIssue[] = [];
  const peopleById = new Map(
    workspace.people.map((person) => [person.id, person]),
  );
  const scoutPatrols = outing.patrols.filter(
    (patrol) => patrol.kind === "scout",
  );
  const assignedScoutIds = new Set(
    scoutPatrols.flatMap((patrol) => patrol.memberIds),
  );

  for (const personId of outing.attendeeIds) {
    const person = peopleById.get(personId);
    if (person?.kind === "scout" && !assignedScoutIds.has(personId)) {
      issues.push({
        id: `unassigned-${personId}`,
        section: "patrols",
        title: `${person.name} needs a patrol`,
        detail: "Attending Scout is not in a camp patrol.",
      });
    }
  }

  for (const patrol of scoutPatrols) {
    if (!patrol.patrolLeaderId) {
      issues.push({
        id: `patrol-leader-${patrol.id}`,
        section: "patrols",
        title: `${patrol.name}: choose a patrol leader`,
        detail: "Select a Scout from this camp patrol.",
      });
    }
    if (!patrol.assistantLeaderId) {
      issues.push({
        id: `assistant-leader-${patrol.id}`,
        section: "patrols",
        title: `${patrol.name}: choose an assistant patrol leader`,
        detail: "Select a Scout from this camp patrol.",
      });
    }
  }

  for (const meal of outing.meals) {
    {
      const requiredMenus =
        meal.service === "troop-wide"
          ? [null]
          : scoutPatrols.length > 0 &&
              meal.menus.every((menu) => menu.patrolId === null)
            ? [null]
            : scoutPatrols.map((patrol) => patrol.id);
      for (const patrolId of requiredMenus) {
        const menu = meal.menus.find((item) => item.patrolId === patrolId);
        if (!menu?.title.trim()) {
          const patrolName = patrolId
            ? outing.patrols.find((item) => item.id === patrolId)?.name
            : "Shared menu";
          issues.push({
            id: `menu-${meal.id}-${patrolId ?? "shared"}`,
            section: "meals",
            title: `${meal.name}: menu needed`,
            detail: patrolName ?? "Add a menu for this meal.",
          });
        }
      }

      for (const patrol of meal.service === "patrol-prepared"
        ? scoutPatrols
        : []) {
        const visitors = meal.visitorAssignments[patrol.id] ?? [];
        const cookRoleIds = new Set(
          outing.dutyRoles
            .filter(
              (role) =>
                role.scope === "staff" &&
                /head cook|assistant cook|asst\.? cook/i.test(role.name),
            )
            .map((role) => role.id),
        );
        const cookingPersonIds = new Set(
          outing.dutyAssignments
            .filter(
              (assignment) =>
                assignment.mealId === meal.id &&
                cookRoleIds.has(assignment.roleId) &&
                assignment.personId,
            )
            .map((assignment) => assignment.personId as string),
        );
        const unavailable = new Set([
          ...(meal.absentPersonIds ?? []),
          ...(meal.visitorUnavailablePersonIds ?? []),
        ]);
        const visitorsAssignedToOtherPatrols = new Set(
          Object.entries(meal.visitorAssignments)
            .filter(([patrolId]) => patrolId !== patrol.id)
            .flatMap(([, ids]) => ids),
        );
        for (const personId of visitors) {
          const person = peopleById.get(personId);
          const visitIsLocked =
            meal.lockedVisitorAssignmentIds?.includes(
              `${patrol.id}:${personId}`,
            ) ?? false;
          if (
            !person ||
            !outing.attendeeIds.includes(personId) ||
            unavailable.has(personId) ||
            cookingPersonIds.has(personId) ||
            visitorsAssignedToOtherPatrols.has(personId)
          ) {
            issues.push({
              id: `visitor-conflict-${meal.id}-${patrol.id}-${personId}`,
              section: "meals",
              title: `${meal.name}: ${visitIsLocked ? "locked visit" : "visit"} conflict`,
              detail: `${person?.name ?? "A removed person"} is unavailable for the ${patrol.name} visit.`,
            });
          }
        }
        const availableVisitors = visitors.filter(
          (personId) =>
            outing.attendeeIds.includes(personId) &&
            !unavailable.has(personId) &&
            !cookingPersonIds.has(personId) &&
            !visitorsAssignedToOtherPatrols.has(personId) &&
            peopleById.has(personId),
        );
        if (availableVisitors.length < outing.visitorTarget) {
          issues.push({
            id: `visitors-${meal.id}-${patrol.id}`,
            section: "meals",
            title: `${meal.name}: ${patrol.name} needs visitors`,
            detail: `${availableVisitors.length} of ${outing.visitorTarget} available staff visitors assigned.`,
          });
        }
      }
    }

    for (const role of outing.dutyRoles) {
      const targets =
        role.scope === "staff"
          ? [null]
          : scoutPatrols.map((patrol) => patrol.id);
      for (const patrolId of targets) {
        const assignedCount = outing.dutyAssignments.filter(
          (assignment) =>
            assignment.mealId === meal.id &&
            assignment.roleId === role.id &&
            assignment.patrolId === patrolId &&
            assignment.personId,
        ).length;
        const requiredCount = getRequiredPeopleCount(role, patrolId);
        if (assignedCount < requiredCount) {
          const patrolName = patrolId
            ? outing.patrols.find((item) => item.id === patrolId)?.name
            : "Staff";
          issues.push({
            id: `duty-${meal.id}-${role.id}-${patrolId ?? "staff"}`,
            section: "duties",
            title: `${meal.name}: ${role.name} needs people`,
            detail: `${patrolName ?? "Patrol"}: ${assignedCount} of ${requiredCount} assigned.`,
          });
        }
      }
    }
  }

  for (const assignment of outing.dutyAssignments) {
    if (!assignment.locked || assignment.personId) continue;
    const role = outing.dutyRoles.find((item) => item.id === assignment.roleId);
    const meal = outing.meals.find((item) => item.id === assignment.mealId);
    issues.push({
      id: `locked-empty-${assignment.id}`,
      section: "duties",
      title: `${meal?.name ?? "Camp duty"}: locked ${role?.name ?? "assignment"} is unassigned`,
      detail:
        "Choose a person or unlock the assignment before changing this suggestion.",
    });
  }

  for (const day of outing.latrineDays ?? []) {
    const assignment = outing.latrineAssignments?.find(
      (item) => item.day === day,
    );
    if (!assignment?.patrolId || !assignment.staffId) {
      issues.push({
        id: `latrine-${day}`,
        section: "duties",
        title: `${day}: latrine duty needs people`,
        detail: "Assign a Scout patrol and a staff member.",
      });
    }
  }

  for (const item of outing.equipment) {
    const patrolLeaderId = item.patrolId
      ? outing.patrols.find((patrol) => patrol.id === item.patrolId)
          ?.patrolLeaderId
      : undefined;
    if (!item.provided && !item.assigneeId && !patrolLeaderId) {
      const patrolName = item.patrolId
        ? outing.patrols.find((patrol) => patrol.id === item.patrolId)?.name
        : "Troop";
      issues.push({
        id: `gear-${item.id}`,
        section: "equipment",
        title: `${item.name}: person needed`,
        detail: `${patrolName ?? "Patrol"} equipment has no assigned person.`,
      });
    }
  }

  return issues;
}
