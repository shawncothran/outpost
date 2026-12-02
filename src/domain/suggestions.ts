import type { DutyAssignment, Meal, Outing, Person } from "./model";
import { getRequiredPeopleCount } from "./planning";

const STAFF_KINDS = new Set(["adult", "ranger", "youth-leader"]);

function assignmentSlot(assignment: DutyAssignment, peers: DutyAssignment[]) {
  return (
    assignment.slot ??
    peers
      .filter(
        (peer) =>
          peer.roleId === assignment.roleId &&
          peer.patrolId === assignment.patrolId,
      )
      .indexOf(assignment)
  );
}

export function generateSuggestions(outing: Outing, people: Person[]): Outing {
  const staffLocked = outing.lockedSections.includes("staff-duties");
  const patrolLocked = outing.lockedSections.includes("patrol-duties");
  const visitorsLocked = outing.lockedSections.includes("meal-visits");
  const latrineLocked = outing.lockedSections.includes("latrine-duties");
  const scoutPatrols = outing.patrols.filter(
    (patrol) => patrol.kind === "scout",
  );
  const dutyExemptStaff = new Set([
    ...(outing.dutyExemptPersonIds ?? []),
    ...(outing.eatingOnlyStaffIds ?? []),
  ]);
  const rolesById = new Map(outing.dutyRoles.map((role) => [role.id, role]));
  let dutyAssignments = outing.dutyAssignments.filter((assignment) => {
    const role = rolesById.get(assignment.roleId);
    return (
      assignment.locked ||
      (role?.scope === "staff" && staffLocked) ||
      (role?.scope === "patrol" && patrolLocked)
    );
  });
  const dutyCounts = new Map(people.map((person) => [person.id, 0]));
  const roleCounts = new Map<string, number>();
  for (const assignment of dutyAssignments) {
    if (assignment.personId) {
      dutyCounts.set(
        assignment.personId,
        (dutyCounts.get(assignment.personId) ?? 0) + 1,
      );
      const key = `${assignment.personId}:${assignment.roleId}`;
      roleCounts.set(key, (roleCounts.get(key) ?? 0) + 1);
    }
  }

  for (const meal of outing.meals) {
    const unavailable = new Set([
      ...(meal.absentPersonIds ?? []),
      ...dutyAssignments
        .filter(
          (assignment) => assignment.mealId === meal.id && assignment.personId,
        )
        .map((assignment) => assignment.personId as string),
    ]);
    const attending = new Set(
      outing.attendeeIds.filter(
        (personId) => !meal.absentPersonIds?.includes(personId),
      ),
    );
    const mealAssignments = dutyAssignments.filter(
      (assignment) => assignment.mealId === meal.id,
    );

    const addRoleAssignments = (
      scope: "staff" | "patrol",
      patrolId: string | null,
    ) => {
      const sectionLocked = scope === "staff" ? staffLocked : patrolLocked;
      if (
        sectionLocked ||
        (scope === "patrol" && meal.service !== "patrol-prepared")
      )
        return;
      for (const role of outing.dutyRoles.filter(
        (item) => item.scope === scope,
      )) {
        const existing = mealAssignments.filter(
          (assignment) =>
            assignment.roleId === role.id && assignment.patrolId === patrolId,
        );
        const requiredCount = getRequiredPeopleCount(role, patrolId);
        for (let slot = 0; slot < requiredCount; slot += 1) {
          if (
            existing.some(
              (assignment) =>
                assignmentSlot(assignment, mealAssignments) === slot,
            )
          )
            continue;
          const eligible = people.filter(
            (person) =>
              attending.has(person.id) &&
              (scope === "staff"
                ? STAFF_KINDS.has(person.kind) &&
                  !dutyExemptStaff.has(person.id)
                : person.kind === "scout" &&
                  scoutPatrols
                    .find((patrol) => patrol.id === patrolId)
                    ?.memberIds.includes(person.id)),
          );
          const distinctCandidates = eligible.filter(
            (person) => !unavailable.has(person.id),
          );
          const candidates =
            distinctCandidates.length > 0 ? distinctCandidates : eligible;
          candidates.sort((left, right) => {
            const score = (person: Person) =>
              (dutyCounts.get(person.id) ?? 0) * 10 +
              (roleCounts.get(`${person.id}:${role.id}`) ?? 0) * 20 +
              (unavailable.has(person.id) ? 1000 : 0);
            return (
              score(left) - score(right) || left.name.localeCompare(right.name)
            );
          });
          const selected = candidates[0];
          if (!selected) continue;
          const assignment: DutyAssignment = {
            id: `${meal.id}-${role.id}-${patrolId ?? "staff"}-${slot}`,
            mealId: meal.id,
            roleId: role.id,
            personId: selected.id,
            patrolId,
            slot,
            locked: false,
          };
          dutyAssignments.push(assignment);
          mealAssignments.push(assignment);
          unavailable.add(selected.id);
          dutyCounts.set(selected.id, (dutyCounts.get(selected.id) ?? 0) + 1);
          const key = `${selected.id}:${role.id}`;
          roleCounts.set(key, (roleCounts.get(key) ?? 0) + 1);
        }
      }
    };

    addRoleAssignments("staff", null);
    for (const patrol of scoutPatrols) addRoleAssignments("patrol", patrol.id);
  }

  const staffVisits = new Map<string, number>();
  const patrolVisits = new Map<string, number>();
  const guardianVisits = new Set<string>();
  const updatedMeals: Meal[] = outing.meals.map((meal) => {
    if (visitorsLocked || meal.service !== "patrol-prepared") return meal;
    const mealAssignments = dutyAssignments.filter(
      (assignment) => assignment.mealId === meal.id,
    );
    const cookRoleIds = new Set(
      outing.dutyRoles
        .filter(
          (role) =>
            role.scope === "staff" &&
            /head cook|assistant cook|asst\.? cook/i.test(role.name),
        )
        .map((role) => role.id),
    );
    const cooks = new Set(
      mealAssignments
        .filter(
          (assignment) =>
            cookRoleIds.has(assignment.roleId) && assignment.personId,
        )
        .map((assignment) => assignment.personId as string),
    );
    const eligible = people.filter(
      (person) =>
        STAFF_KINDS.has(person.kind) &&
        !outing.eatingOnlyStaffIds?.includes(person.id) &&
        outing.attendeeIds.includes(person.id) &&
        !meal.absentPersonIds?.includes(person.id) &&
        !meal.visitorUnavailablePersonIds?.includes(person.id) &&
        !cooks.has(person.id),
    );
    const fixedVisits = meal.lockedVisitorAssignmentIds ?? [];
    const assignments: Record<string, string[]> = {};
    const used = new Set<string>();
    for (const key of fixedVisits) {
      const [patrolId, personId] = key.split(":");
      const assignmentStillPresent =
        patrolId &&
        personId &&
        meal.visitorAssignments[patrolId]?.includes(personId);
      if (patrolId && personId && assignmentStillPresent) {
        assignments[patrolId] = [...(assignments[patrolId] ?? []), personId];
        used.add(personId);
      }
    }

    const spl = eligible.find(
      (person) => person.leadershipRole === "SPL" && !used.has(person.id),
    );
    const aspl = eligible.find(
      (person) => person.leadershipRole === "ASPL" && !used.has(person.id),
    );
    const pairPatrol =
      spl && aspl && outing.visitorTarget >= 2
        ? scoutPatrols
            .slice()
            .sort(
              (left, right) =>
                (patrolVisits.get(left.id) ?? 0) -
                (patrolVisits.get(right.id) ?? 0),
            )[0]
        : undefined;
    if (pairPatrol && spl && aspl && !assignments[pairPatrol.id]) {
      assignments[pairPatrol.id] = [spl.id, aspl.id];
      used.add(spl.id);
      used.add(aspl.id);
      staffVisits.set(spl.id, (staffVisits.get(spl.id) ?? 0) + 1);
      staffVisits.set(aspl.id, (staffVisits.get(aspl.id) ?? 0) + 1);
      patrolVisits.set(
        pairPatrol.id,
        (patrolVisits.get(pairPatrol.id) ?? 0) + 2,
      );
    }

    for (const patrol of scoutPatrols) {
      assignments[patrol.id] ??= [];
      const attendingScouts = patrol.memberIds.filter(
        (id) =>
          outing.attendeeIds.includes(id) &&
          !meal.absentPersonIds?.includes(id),
      );
      const parents = new Set(
        attendingScouts.flatMap(
          (id) => people.find((person) => person.id === id)?.guardianIds ?? [],
        ),
      );
      while (assignments[patrol.id].length < outing.visitorTarget) {
        const candidates = eligible.filter((person) => !used.has(person.id));
        candidates.sort((left, right) => {
          const score = (person: Person) =>
            (parents.has(person.id) &&
            !guardianVisits.has(`${person.id}:${patrol.id}`)
              ? -100
              : 0) +
            (patrolVisits.get(`${person.id}:${patrol.id}`) ?? 0) * 12 +
            (staffVisits.get(person.id) ?? 0) * 4;
          return (
            score(left) - score(right) || left.name.localeCompare(right.name)
          );
        });
        const selected = candidates[0];
        if (!selected) break;
        assignments[patrol.id].push(selected.id);
        used.add(selected.id);
        staffVisits.set(selected.id, (staffVisits.get(selected.id) ?? 0) + 1);
        patrolVisits.set(
          `${selected.id}:${patrol.id}`,
          (patrolVisits.get(`${selected.id}:${patrol.id}`) ?? 0) + 1,
        );
        if (parents.has(selected.id))
          guardianVisits.add(`${selected.id}:${patrol.id}`);
      }
    }
    return { ...meal, visitorAssignments: assignments };
  });
  let latrineAssignments = outing.latrineAssignments ?? [];
  if (!latrineLocked) {
    latrineAssignments = latrineAssignments.filter(
      (assignment) => assignment.locked,
    );
    const patrolCounts = new Map(scoutPatrols.map((patrol) => [patrol.id, 0]));
    const staffCounts = new Map(people.map((person) => [person.id, 0]));
    for (const assignment of latrineAssignments) {
      if (assignment.patrolId)
        patrolCounts.set(
          assignment.patrolId,
          (patrolCounts.get(assignment.patrolId) ?? 0) + 1,
        );
      if (assignment.staffId)
        staffCounts.set(
          assignment.staffId,
          (staffCounts.get(assignment.staffId) ?? 0) + 1,
        );
    }
    for (const day of outing.latrineDays ?? []) {
      if (latrineAssignments.some((assignment) => assignment.day === day))
        continue;
      const patrol = scoutPatrols
        .slice()
        .sort(
          (left, right) =>
            (patrolCounts.get(left.id) ?? 0) -
              (patrolCounts.get(right.id) ?? 0) ||
            left.name.localeCompare(right.name),
        )[0];
      const candidates = people.filter(
        (person) =>
          (person.kind === "ranger" || person.kind === "adult") &&
          outing.attendeeIds.includes(person.id) &&
          !dutyExemptStaff.has(person.id),
      );
      const minStaffAssignments = candidates.length
        ? Math.min(
            ...candidates.map((person) => staffCounts.get(person.id) ?? 0),
          )
        : 0;
      const leastAssignedStaff = candidates.filter(
        (person) => (staffCounts.get(person.id) ?? 0) === minStaffAssignments,
      );
      const staff = leastAssignedStaff.length
        ? leastAssignedStaff[
            Math.floor(Math.random() * leastAssignedStaff.length)
          ]
        : undefined;
      if (patrol)
        patrolCounts.set(patrol.id, (patrolCounts.get(patrol.id) ?? 0) + 1);
      if (staff)
        staffCounts.set(staff.id, (staffCounts.get(staff.id) ?? 0) + 1);
      latrineAssignments.push({
        day,
        patrolId: patrol?.id ?? null,
        staffId: staff?.id ?? null,
        locked: false,
      });
    }
  }

  return {
    ...outing,
    dutyAssignments,
    meals: updatedMeals,
    latrineAssignments,
  };
}
