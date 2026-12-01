import {
  ArrowLeft,
  ArrowRight,
  Check,
  ClipboardPaste,
  LockKeyhole,
  X,
} from "lucide-react";
import { useEffect, useMemo, useState } from "react";
import { importSpreadsheetSnapshot } from "../domain/sheetsImport";
import type { SheetImportResult } from "../domain/sheetsImport";

const steps = [
  { title: "Staff & families", detail: "Staff Roster · columns A and B" },
  {
    title: "Camp patrols",
    detail: "Patrol Roster · SPL/ASPL and patrol columns",
  },
  {
    title: "Reference data",
    detail: "Meals, roles, latrine days, and exclusions",
  },
  { title: "Review import", detail: "Check counts before loading locally" },
];

export default function SheetsImportWizard({
  onClose,
  onImport,
  storageMode,
}: {
  onClose: () => void;
  onImport: (result: SheetImportResult) => void;
  storageMode: "local" | "remote";
}) {
  const [step, setStep] = useState(0);
  const [staffRoster, setStaffRoster] = useState("");
  const [patrolRoster, setPatrolRoster] = useState("");
  const [referenceData, setReferenceData] = useState("");
  const [unitName, setUnitName] = useState("Troop 55");
  useEffect(() => {
    const closeOnEscape = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    window.addEventListener("keydown", closeOnEscape);
    return () => window.removeEventListener("keydown", closeOnEscape);
  }, [onClose]);
  const fields = [
    { value: staffRoster, update: setStaffRoster },
    { value: patrolRoster, update: setPatrolRoster },
    { value: referenceData, update: setReferenceData },
  ];
  const parsed = useMemo(() => {
    if (!staffRoster.trim() || !patrolRoster.trim() || !referenceData.trim())
      return null;
    return importSpreadsheetSnapshot({
      staffRoster,
      patrolRoster,
      referenceData,
      unitName,
    });
  }, [staffRoster, patrolRoster, referenceData, unitName]);
  const canContinue = step === 3 || Boolean(fields[step]?.value.trim());

  return (
    <div
      className="dialog-backdrop import-backdrop"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <section
        className="dialog-panel import-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="import-title"
      >
        <header className="dialog-heading">
          <div>
            <p className="eyebrow">Local spreadsheet import</p>
            <h2 id="import-title">Bring in your planning sheets</h2>
          </div>
          <button
            className="icon-button"
            type="button"
            onClick={onClose}
            aria-label="Close import"
          >
            <X size={18} />
          </button>
        </header>
        <ol className="wizard-progress">
          {steps.map((item, index) => (
            <li
              key={item.title}
              className={`${index === step ? "current" : ""} ${index < step ? "complete" : ""}`}
            >
              <span>{index < step ? <Check size={14} /> : index + 1}</span>
              <div>
                <strong>{item.title}</strong>
                <small>{item.detail}</small>
              </div>
            </li>
          ))}
        </ol>
        <div className="import-privacy">
          <LockKeyhole size={15} />
          <span>
            {storageMode === "remote"
              ? "This roster will be saved to your authenticated unit workspace. Only leaders authorized for this unit can access it."
              : "This import stays in this browser on this device. Names are not uploaded or committed."}
          </span>
        </div>
        {step < 3 ? (
          <div className="import-step">
            <div className="import-step-copy">
              <ClipboardPaste size={20} />
              <div>
                <h3>{steps[step].title}</h3>
                <p>
                  In Google Sheets, select the cells and copy. Paste the range
                  including its header, or choose a CSV/TSV file for this sheet.
                </p>
              </div>
            </div>
            <label className="import-file-button">
              Choose CSV / TSV
              <input
                type="file"
                accept=".csv,.tsv,text/csv,text/tab-separated-values"
                onChange={async (event) => {
                  const file = event.currentTarget.files?.[0];
                  if (file) fields[step].update(await file.text());
                  event.currentTarget.value = "";
                }}
              />
            </label>
            <label className="field-label">
              <span className="sr-only">Paste {steps[step].detail}</span>
              <textarea
                rows={9}
                value={fields[step].value}
                onChange={(event) => fields[step].update(event.target.value)}
                placeholder={
                  step === 0
                    ? "Staff\tChildren\nExample Adult\tExample Scout"
                    : step === 1
                      ? "SPL/ASPL\tCoyote\tPhoenix\nExample SPL\tExample Scout"
                      : "Meals\tStaff Roles\tScout Roles\tLatrine Days\tExcluded Staff\tEating Only Staff\tPatrol Names\nSunday Dinner\tHead Cook\tCook\tMonday\t\t\tCoyote"
                }
                autoFocus
              />
            </label>
          </div>
        ) : (
          <div className="import-review">
            <label className="field-label">
              Unit name
              <input
                value={unitName}
                onChange={(event) => setUnitName(event.target.value)}
              />
            </label>
            {parsed ? (
              <>
                <div className="import-stat-grid">
                  <div>
                    <strong>
                      {
                        parsed.workspace.people.filter(
                          (person) => person.kind === "scout",
                        ).length
                      }
                    </strong>
                    <span>Scouts</span>
                  </div>
                  <div>
                    <strong>
                      {
                        parsed.workspace.people.filter(
                          (person) => person.kind === "adult",
                        ).length
                      }
                    </strong>
                    <span>Adults</span>
                  </div>
                  <div>
                    <strong>
                      {
                        parsed.workspace.outings[0].patrols.filter(
                          (patrol) => patrol.kind === "scout",
                        ).length
                      }
                    </strong>
                    <span>Patrols</span>
                  </div>
                  <div>
                    <strong>{parsed.workspace.outings[0].meals.length}</strong>
                    <span>Meals</span>
                  </div>
                </div>
                <div className="import-preview-block">
                  <strong>Scout patrols</strong>
                  <p>
                    {parsed.workspace.outings[0].patrols
                      .filter((patrol) => patrol.kind === "scout")
                      .map(
                        (patrol) =>
                          `${patrol.name} (${patrol.memberIds.length})`,
                      )
                      .join(" · ") || "No patrols found; check the header row."}
                  </p>
                  <strong>Family links</strong>
                  <p>
                    {
                      parsed.workspace.people.filter(
                        (person) => person.guardianIds?.length,
                      ).length
                    }{" "}
                    parent / Scout relationships
                  </p>
                  <strong>Outpost 2027 meals</strong>
                  <p>
                    {
                      parsed.workspace.outings[0].meals.filter(
                        (meal) => meal.service === "troop-wide",
                      ).length
                    }{" "}
                    troop-wide ·{" "}
                    {
                      parsed.workspace.outings[0].meals.filter(
                        (meal) => meal.service === "patrol-prepared",
                      ).length
                    }{" "}
                    patrol-prepared
                  </p>
                </div>
                <div className="import-warnings">
                  {parsed.warnings.map((warning) => (
                    <p key={warning}>{warning}</p>
                  ))}
                </div>
              </>
            ) : (
              <div className="empty-note">
                Paste all three sheet ranges to review the import.
              </div>
            )}
          </div>
        )}
        <footer className="dialog-actions wizard-actions">
          <button
            className="quiet-button"
            type="button"
            onClick={() =>
              step === 0 ? onClose() : setStep((current) => current - 1)
            }
          >
            <ArrowLeft size={15} />
            {step === 0 ? "Cancel" : "Back"}
          </button>
          {step < 3 ? (
            <button
              className="primary-button"
              type="button"
              disabled={!canContinue}
              onClick={() => setStep((current) => current + 1)}
            >
              Continue <ArrowRight size={15} />
            </button>
          ) : (
            <button
              className="primary-button"
              type="button"
              disabled={!parsed}
              onClick={() => parsed && onImport(parsed)}
            >
              Load this plan <Check size={15} />
            </button>
          )}
        </footer>
      </section>
    </div>
  );
}
