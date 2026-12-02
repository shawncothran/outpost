import type { UnitWorkspace } from "./model";

export function deletePersonFromWorkspace(
  workspace: UnitWorkspace,
  personId: string,
): UnitWorkspace {
  return {
    ...workspace,
    people: workspace.people
      .filter((person) => person.id !== personId)
      .map((person) => ({
        ...person,
        guardianIds: person.guardianIds?.filter(
          (guardianId) => guardianId !== personId,
        ),
      })),
    outings: workspace.outings.map((outing) => ({
      ...outing,
      attendeeIds: outing.attendeeIds.filter((id) => id !== personId),
      patrols: outing.patrols.map((patrol) => ({
        ...patrol,
        memberIds: patrol.memberIds.filter((id) => id !== personId),
        patrolLeaderId:
          patrol.patrolLeaderId === personId
            ? undefined
            : patrol.patrolLeaderId,
        assistantLeaderId:
          patrol.assistantLeaderId === personId
            ? undefined
            : patrol.assistantLeaderId,
      })),
      meals: outing.meals.map((meal) => ({
        ...meal,
        absentPersonIds: meal.absentPersonIds?.filter((id) => id !== personId),
        visitorAssignments: Object.fromEntries(
          Object.entries(meal.visitorAssignments).map(([patrolId, ids]) => [
            patrolId,
            ids.filter((id) => id !== personId),
          ]),
        ),
        lockedVisitorAssignmentIds: meal.lockedVisitorAssignmentIds?.filter(
          (key) => !key.endsWith(`:${personId}`),
        ),
      })),
      dutyAssignments: outing.dutyAssignments.map((assignment) =>
        assignment.personId === personId
          ? { ...assignment, personId: null }
          : assignment,
      ),
      equipment: outing.equipment.map((item) =>
        item.assigneeId === personId ? { ...item, assigneeId: null } : item,
      ),
      latrineAssignments: outing.latrineAssignments?.map((assignment) =>
        assignment.staffId === personId
          ? { ...assignment, staffId: null }
          : assignment,
      ),
      dutyExemptPersonIds: outing.dutyExemptPersonIds?.filter(
        (id) => id !== personId,
      ),
      eatingOnlyStaffIds: outing.eatingOnlyStaffIds?.filter(
        (id) => id !== personId,
      ),
    })),
  };
}
