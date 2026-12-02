import { describe, expect, it, vi } from "vitest";
import {
  getMealServingCount,
  getPlanningIssues,
  getRecommendedVisitorTarget,
} from "./planning";
import { createSampleWorkspace } from "./sampleWorkspace";
import { generateSuggestions } from "./suggestions";

describe("planning summary", () => {
  it("counts each attending person once in a patrol meal", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    outing.meals[0].visitorAssignments["outpost-1"] = ["adult-1", "adult-3"];

    expect(
      getMealServingCount(
        outing,
        outing.meals[0].id,
        "outpost-1",
        workspace.people,
      ),
    ).toBe(8);
  });

  it("excludes people absent from that meal from serving counts", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    outing.meals[0].absentPersonIds = ["scout-1"];

    expect(
      getMealServingCount(
        outing,
        outing.meals[0].id,
        "outpost-1",
        workspace.people,
      ),
    ).toBe(5);
  });

  it("surfaces unassigned attendees, duties, menus, visits, and equipment", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    outing.equipment.push({
      id: "missing-gear",
      name: "Tent pegs",
      patrolId: null,
      provided: false,
      assigneeId: null,
    });
    const issues = getPlanningIssues(workspace, outing);
    const sections = new Set(issues.map((issue) => issue.section));

    expect(sections.has("meals")).toBe(true);
    expect(sections.has("duties")).toBe(true);
    expect(sections.has("equipment")).toBe(true);
    expect(issues.some((issue) => issue.title.includes("menu needed"))).toBe(
      true,
    );
    expect(issues.some((issue) => issue.title.includes("person needed"))).toBe(
      true,
    );
  });

  it("does not require a separate assignment for troop-provided equipment", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    const issues = getPlanningIssues(workspace, outing);

    expect(
      issues.some((issue) => issue.id === "gear-outpost-chuckbox-outpost-1"),
    ).toBe(false);
    expect(issues.some((issue) => issue.id === "gear-outpost-dining-fly")).toBe(
      false,
    );
    outing.equipment.push({
      id: "unassigned-troop-gear",
      name: "Tent pegs",
      patrolId: null,
      provided: false,
      assigneeId: null,
    });
    expect(
      getPlanningIssues(workspace, outing).some(
        (issue) => issue.id === "gear-unassigned-troop-gear",
      ),
    ).toBe(true);
  });

  it("preserves locked assignments and keeps each visitor to one patrol per meal", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    const firstSuggestion = generateSuggestions(outing, workspace.people);
    firstSuggestion.dutyAssignments[0].locked = true;
    const lockedAssignment = firstSuggestion.dutyAssignments[0];
    const result = generateSuggestions(firstSuggestion, workspace.people);

    expect(result.dutyAssignments).toContainEqual(lockedAssignment);
    for (const meal of result.meals) {
      const visitors = Object.values(meal.visitorAssignments).flat();
      expect(new Set(visitors).size).toBe(visitors.length);
    }
  });

  it("keeps head cooks and assistant cooks out of patrol visits", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    const result = generateSuggestions(outing, workspace.people);
    const meal = result.meals.find((item) => item.id === outing.meals[0].id);
    if (!meal) throw new Error("Sample should include patrol-prepared meals");

    const cookRoleIds = new Set(["head-cook", "assistant-cook"]);
    const cooks = new Set(
      result.dutyAssignments
        .filter(
          (assignment) =>
            assignment.mealId === meal.id &&
            cookRoleIds.has(assignment.roleId) &&
            assignment.personId,
        )
        .map((assignment) => assignment.personId as string),
    );
    const visitors = new Set(Object.values(meal.visitorAssignments).flat());

    expect([...cooks].some((personId) => visitors.has(personId))).toBe(false);
  });

  it("schedules a parent visit with their Scout's patrol when feasible", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    const result = generateSuggestions(outing, workspace.people);

    expect(
      result.meals.some((meal) =>
        (meal.visitorAssignments["outpost-1"] ?? []).includes("adult-1"),
      ),
    ).toBe(true);
  });

  it("rotates meal visits between available Rangers and Greybeards without category preference", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    outing.patrols = outing.patrols
      .filter((patrol) => patrol.kind === "scout")
      .slice(0, 1);
    outing.attendeeIds = ["scout-1", "adult-1", "ranger-1"];
    outing.meals = outing.meals
      .filter((meal) => meal.service === "patrol-prepared")
      .slice(0, 2);
    outing.dutyRoles = [];
    outing.dutyAssignments = [];
    outing.visitorTarget = 1;

    const result = generateSuggestions(outing, workspace.people);
    const visits = result.meals.map(
      (meal) => meal.visitorAssignments["outpost-1"]?.[0],
    );

    expect(new Set(visits)).toEqual(new Set(["adult-1", "ranger-1"]));
  });

  it("respects visit-only unavailability without marking the person absent", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    const meal = outing.meals[0];
    meal.visitorUnavailablePersonIds = ["ranger-1"];
    const result = generateSuggestions(outing, workspace.people);

    expect(meal.absentPersonIds).not.toContain("ranger-1");
    expect(
      Object.values(result.meals[0].visitorAssignments).flat(),
    ).not.toContain("ranger-1");
  });

  it("recommends a visitor target based on staff and patrol counts", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;

    expect(getRecommendedVisitorTarget(outing, workspace.people)).toBe(3);
    outing.attendeeIds = outing.attendeeIds.filter(
      (id) => !id.startsWith("adult-") && id !== "spl" && id !== "aspl",
    );
    expect(getRecommendedVisitorTarget(outing, workspace.people)).toBe(0);
  });

  it("keeps attend-only adults out of jobs but eligible for patrol visits", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    outing.dutyExemptPersonIds = ["adult-1"];
    outing.eatingOnlyStaffIds = ["adult-2"];
    const result = generateSuggestions(outing, workspace.people);

    expect(
      result.dutyAssignments.some(
        (assignment) =>
          assignment.personId === "adult-1" ||
          assignment.personId === "adult-2",
      ),
    ).toBe(false);
    expect(
      Object.values(
        result.meals.flatMap((meal) => Object.values(meal.visitorAssignments)),
      )
        .flat()
        .some((personId) => personId === "adult-2"),
    ).toBe(false);
    expect(
      Object.values(
        result.meals.flatMap((meal) => Object.values(meal.visitorAssignments)),
      )
        .flat()
        .some((personId) => personId === "adult-1"),
    ).toBe(true);
  });

  it("overrides duty coverage for one patrol without changing other patrols", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    const role = outing.dutyRoles.find((item) => item.id === "patrol-cook")!;
    role.peopleCountByPatrolId = { "outpost-1": 2 };

    const result = generateSuggestions(outing, workspace.people);
    const meal = outing.meals[0];
    const firstPatrolSlots = result.dutyAssignments.filter(
      (assignment) =>
        assignment.mealId === meal.id &&
        assignment.roleId === role.id &&
        assignment.patrolId === "outpost-1",
    ).length;
    const secondPatrolSlots = result.dutyAssignments.filter(
      (assignment) =>
        assignment.mealId === meal.id &&
        assignment.roleId === role.id &&
        assignment.patrolId === "outpost-2",
    ).length;

    expect(firstPatrolSlots).toBe(2);
    expect(secondPatrolSlots).toBe(1);
  });

  it("preserves locked visitor assignments while generating the rest of the rota", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    const meal = outing.meals.find(
      (item) => item.service === "patrol-prepared",
    )!;
    meal.visitorAssignments["outpost-1"] = ["ranger-1"];
    meal.lockedVisitorAssignmentIds = ["outpost-1:ranger-1"];

    const result = generateSuggestions(outing, workspace.people);
    const updatedMeal = result.meals.find((item) => item.id === meal.id)!;

    expect(updatedMeal.visitorAssignments["outpost-1"]).toContain("ranger-1");
    expect(updatedMeal.lockedVisitorAssignmentIds).toContain(
      "outpost-1:ranger-1",
    );
  });

  it("keeps a locked visit when the visitor becomes absent and flags the conflict", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    const meal = outing.meals[0];
    meal.visitorAssignments["outpost-1"] = ["ranger-1"];
    meal.lockedVisitorAssignmentIds = ["outpost-1:ranger-1"];
    meal.absentPersonIds = ["ranger-1"];

    const result = generateSuggestions(outing, workspace.people);
    const updatedMeal = result.meals.find((item) => item.id === meal.id)!;
    const issues = getPlanningIssues(workspace, result);

    expect(updatedMeal.visitorAssignments["outpost-1"]).toContain("ranger-1");
    expect(
      issues.some(
        (issue) =>
          issue.id === `visitor-conflict-${meal.id}-outpost-1-ranger-1`,
      ),
    ).toBe(true);
  });

  it("randomizes latrine staff among equally available adults and Rangers", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "outpost-2027",
    )!;
    outing.latrineDays = ["Monday"];
    vi.spyOn(Math, "random").mockReturnValue(0);
    const adultSelected = generateSuggestions(outing, workspace.people)
      .latrineAssignments?.[0].staffId;
    vi.spyOn(Math, "random").mockReturnValue(0.999);
    const rangerSelected = generateSuggestions(outing, workspace.people)
      .latrineAssignments?.[0].staffId;
    vi.restoreAllMocks();

    expect(
      workspace.people.find((person) => person.id === adultSelected)?.kind,
    ).toBe("adult");
    expect(
      workspace.people.find((person) => person.id === rangerSelected)?.kind,
    ).toBe("ranger");
  });
});
