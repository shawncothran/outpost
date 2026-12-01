import { describe, expect, it } from "vitest";
import { applyEquipmentTemplates } from "./equipmentTemplates";
import { createSampleWorkspace } from "./sampleWorkspace";

describe("equipment templates", () => {
  it("copies patrol items once per Scout patrol and troop items once", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "backpacker-weekend",
    )!;
    const templates = [
      {
        id: "tarps",
        name: "Dining fly",
        scope: "patrol" as const,
        provided: false,
      },
      {
        id: "lanterns",
        name: "Lanterns",
        scope: "troop" as const,
        provided: true,
      },
    ];
    const result = applyEquipmentTemplates(outing, templates);

    expect(
      result.equipment.filter((item) => item.name === "Dining fly"),
    ).toHaveLength(2);
    expect(
      result.equipment.filter((item) => item.name === "Lanterns"),
    ).toHaveLength(1);
  });

  it("does not duplicate items when a template is applied twice", () => {
    const workspace = createSampleWorkspace();
    const outing = workspace.outings.find(
      (item) => item.id === "backpacker-weekend",
    )!;
    const templates = [
      {
        id: "lanterns",
        name: "Lanterns",
        scope: "troop" as const,
        provided: true,
      },
    ];
    const first = applyEquipmentTemplates(outing, templates);
    const second = applyEquipmentTemplates(first, templates);

    expect(second.equipment).toHaveLength(first.equipment.length);
  });
});
