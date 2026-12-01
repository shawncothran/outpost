import { describe, expect, it } from "vitest";
import { createSampleWorkspace } from "./sampleWorkspace";
import { deletePersonFromWorkspace } from "./people";

describe("person deletion", () => {
  it("removes a person from roster relationships and attendance", () => {
    const workspace = createSampleWorkspace();
    const deleted = deletePersonFromWorkspace(workspace, "adult-1");
    const scout = deleted.people.find((person) => person.id === "scout-1");

    expect(deleted.people.some((person) => person.id === "adult-1")).toBe(
      false,
    );
    expect(scout?.guardianIds).toEqual([]);
    expect(
      deleted.outings.every(
        (outing) => !outing.attendeeIds.includes("adult-1"),
      ),
    ).toBe(true);
    expect(
      deleted.outings.every((outing) =>
        outing.patrols.every((patrol) => !patrol.memberIds.includes("adult-1")),
      ),
    ).toBe(true);
  });

  it("keeps affected duties visible without retaining the deleted name", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    outing.dutyAssignments.push({
      id: "delete-test",
      mealId: outing.meals[0].id,
      roleId: "head-cook",
      personId: "adult-1",
      patrolId: null,
      slot: 1,
      locked: true,
    });
    outing.equipment.push({
      id: "delete-test-gear",
      name: "Cook kit",
      patrolId: null,
      provided: false,
      assigneeId: "adult-1",
    });
    outing.latrineAssignments = [
      {
        day: "Monday",
        patrolId: "outpost-1",
        staffId: "adult-1",
        locked: true,
      },
    ];

    const deleted = deletePersonFromWorkspace(workspace, "adult-1");
    const updatedOuting = deleted.outings.find(
      (item) => item.id === outing.id,
    )!;
    const duty = updatedOuting.dutyAssignments.find(
      (assignment) => assignment.id === "delete-test",
    );

    expect(duty).toMatchObject({ personId: null, locked: true });
    expect(
      updatedOuting.equipment.find((item) => item.id === "delete-test-gear")
        ?.assigneeId,
    ).toBeNull();
    expect(updatedOuting.latrineAssignments?.[0]).toMatchObject({
      staffId: null,
      locked: true,
    });
    expect(deleted.people.some((person) => person.id === "adult-1")).toBe(
      false,
    );
    expect(
      deleted.outings.flatMap((item) => item.attendeeIds).includes("adult-1"),
    ).toBe(false);
    expect(
      deleted.outings
        .flatMap((item) => item.dutyAssignments)
        .some((assignment) => assignment.personId === "adult-1"),
    ).toBe(false);
  });
});
