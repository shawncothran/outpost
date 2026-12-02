import { describe, expect, it } from "vitest";
import { importSpreadsheetSnapshot } from "./sheetsImport";

const sampleSheets = {
  staffRoster: "Staff\tChildren\nAdult One\tScout One\nAdult Meals\t",
  patrolRoster:
    "SPL/ASPL\tFalcons\tOwls\nYouth SPL\tScout One\tScout Two\nYouth ASPL\t\tScout Three",
  referenceData:
    "Meals\tStaff Roles\tScout Roles\tLatrine Days\tExcluded Staff\tEating Only Staff\tPatrol Names\nSunday Dinner\tHead Cook\tCook\tMonday\tAdult One\tAdult Meals\tFalcons\nWednesday Dinner\tAsst. Cook\tWater Man\tTuesday\t\t\tOwls",
};

describe("Google Sheets snapshot import", () => {
  it("maps roster members, leadership, and parent-child links", () => {
    const result = importSpreadsheetSnapshot(sampleSheets);
    const scout = result.workspace.people.find(
      (person) => person.name === "Scout One",
    );
    const adult = result.workspace.people.find(
      (person) => person.name === "Adult One",
    );
    const spl = result.workspace.people.find(
      (person) => person.name === "Youth SPL",
    );

    expect(scout?.guardianIds).toEqual([adult?.id]);
    expect(spl?.leadershipRole).toBe("SPL");
    expect(
      result.workspace.outings[0].patrols.find(
        (patrol) => patrol.name === "Falcons",
      )?.memberIds,
    ).toContain(scout?.id);
  });

  it("maps troop-wide meals, patrol meals, and reference-data exclusions", () => {
    const result = importSpreadsheetSnapshot(sampleSheets);
    const outing = result.workspace.outings[0];

    expect(
      outing.meals.find((meal) => meal.name === "Wednesday Dinner")?.service,
    ).toBe("troop-wide");
    expect(
      outing.meals.find((meal) => meal.name === "Sunday Dinner")?.service,
    ).toBe("patrol-prepared");
    expect(
      outing.meals.some(
        (meal) => meal.name === "Monday Lunch" && meal.service === "troop-wide",
      ),
    ).toBe(true);
    expect(outing.latrineDays).toEqual(["Monday", "Tuesday"]);
    expect(outing.dutyExemptPersonIds).toHaveLength(1);
    expect(outing.eatingOnlyStaffIds).toHaveLength(1);
    expect(outing.dutyExemptPersonIds).toContain(
      result.workspace.people.find((person) => person.name === "Adult One")?.id,
    );
    expect(outing.dutyRoles.map((role) => role.name)).toContain("Asst. Cook");
  });

  it("includes the Outpost troop-wide dinner and imports the daily latrine rota", () => {
    const outing = importSpreadsheetSnapshot(sampleSheets).workspace.outings[0];

    expect(
      outing.meals.find((meal) => meal.name === "Wednesday Dinner")?.service,
    ).toBe("troop-wide");
    expect(outing.latrineDays).toEqual(["Monday", "Tuesday"]);
  });

  it("keeps a same-named adult and Scout as separate people", () => {
    const result = importSpreadsheetSnapshot({
      ...sampleSheets,
      staffRoster: "Staff\tChildren\nJordan Smith\tJordan Smith",
      patrolRoster: "SPL/ASPL\tFalcons\nExample SPL\tJordan Smith",
    });
    const matches = result.workspace.people.filter(
      (person) => person.name === "Jordan Smith",
    );

    expect(matches.map((person) => person.kind).sort()).toEqual([
      "adult",
      "scout",
    ]);
    expect(
      matches.find((person) => person.kind === "scout")?.guardianIds,
    ).toEqual([matches.find((person) => person.kind === "adult")?.id]);
  });
});
