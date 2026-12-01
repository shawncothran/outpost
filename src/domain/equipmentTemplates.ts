import type { EquipmentTemplate, Outing } from "./model";

export function applyEquipmentTemplates(
  outing: Outing,
  templates: EquipmentTemplate[],
): Outing {
  const candidates = templates.flatMap((template) => {
    const patrolIds =
      template.scope === "patrol"
        ? outing.patrols
            .filter((patrol) => patrol.kind === "scout")
            .map((patrol) => patrol.id)
        : [null];
    return patrolIds.map((patrolId) => ({
      id: `${outing.id}-${template.id}-${patrolId ?? "troop"}`,
      name: template.name,
      patrolId,
      provided: template.provided,
      assigneeId: null,
    }));
  });
  const existing = new Set(
    outing.equipment.map(
      (item) => `${item.name.toLocaleLowerCase()}:${item.patrolId ?? "troop"}`,
    ),
  );
  const additions = candidates.filter(
    (item) =>
      !existing.has(
        `${item.name.toLocaleLowerCase()}:${item.patrolId ?? "troop"}`,
      ),
  );
  return { ...outing, equipment: [...outing.equipment, ...additions] };
}
