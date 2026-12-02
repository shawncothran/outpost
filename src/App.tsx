import {
  AlertCircle,
  Backpack,
  CalendarDays,
  ClipboardList,
  Download,
  Droplets,
  FileText,
  LayoutDashboard,
  Plus,
  Tent,
  Trash2,
  UsersRound,
  Utensils,
  X,
} from "lucide-react";
import { useEffect, useMemo, useState, type FormEvent } from "react";
import {
  GoogleSignInScreen,
  LoadingScreen,
  NoUnitAccessScreen,
  WorkspaceErrorScreen,
} from "./components/AccessScreens";
import InstallControl from "./components/InstallControl";
import {
  DutiesPanel,
  EquipmentPanel,
  LatrinePanel,
  MealsPanel,
  OverviewPanel,
  PatrolsPanel,
  PeoplePanel,
  PlanPanel,
} from "./components/PlannerViews";
import SheetsImportWizard from "./components/SheetsImportWizard";
import { createEmptyOuting } from "./domain/emptyWorkspace";
import type { Outing, UnitWorkspace } from "./domain/model";
import { deletePersonFromWorkspace } from "./domain/people";
import { getPlanningIssues } from "./domain/planning";
import type { SheetImportResult } from "./domain/sheetsImport";
import { generateSuggestions } from "./domain/suggestions";
import {
  fetchUnitMemberships,
  useSupabaseAuth,
  type UnitMembership,
} from "./hooks/useSupabaseAuth";
import { useWorkspace } from "./hooks/useWorkspace";
import { supabaseConfigIncomplete, supabaseConfigured } from "./lib/supabase";

const sections = [
  {
    id: "overview",
    label: "Overview",
    icon: LayoutDashboard,
    title: "Planning dashboard",
    description: "See the next decisions and what still needs attention.",
  },
  {
    id: "people",
    label: "People",
    icon: UsersRound,
    title: "People & attendance",
    description: "Choose who’s coming and keep useful family links together.",
  },
  {
    id: "patrols",
    label: "Patrols",
    icon: Tent,
    title: "Camp patrols",
    description:
      "Organize this outing’s patrols without changing troop membership.",
  },
  {
    id: "meals",
    label: "Meals",
    icon: Utensils,
    title: "Meals & visitors",
    description: "Set meal formats, menus, recipe notes, and patrol visits.",
  },
  {
    id: "duties",
    label: "Duties",
    icon: ClipboardList,
    title: "Duty rosters",
    description: "Propose a fair rotation, then review and adjust assignments.",
  },
  {
    id: "latrines",
    label: "Latrines",
    icon: Droplets,
    title: "Daily latrine duty",
    description: "Rotate a Scout patrol and a staff member for each day.",
  },
  {
    id: "equipment",
    label: "Equipment",
    icon: Backpack,
    title: "Shared equipment",
    description: "Keep shared gear and its responsible person in one place.",
  },
  {
    id: "plan",
    label: "Print plan",
    icon: FileText,
    title: "Outing plan",
    description: "Choose sections and make a field-ready PDF.",
  },
] as const;

type SectionId = (typeof sections)[number]["id"];

function CreateOutingDialog({
  onClose,
  onCreate,
}: {
  onClose: () => void;
  onCreate: (outing: Outing) => void;
}) {
  const [name, setName] = useState("");
  const [location, setLocation] = useState("");
  const [startsOn, setStartsOn] = useState("");
  const [endsOn, setEndsOn] = useState("");
  useEffect(() => {
    const closeOnEscape = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    window.addEventListener("keydown", closeOnEscape);
    return () => window.removeEventListener("keydown", closeOnEscape);
  }, [onClose]);
  const submit = (event: FormEvent) => {
    event.preventDefault();
    if (!name.trim()) return;
    onCreate({
      id: crypto.randomUUID(),
      name: name.trim(),
      description: "",
      location: location.trim(),
      startsOn,
      endsOn,
      attendeeIds: [],
      patrols: [],
      meals: [],
      dutyRoles: [],
      dutyAssignments: [],
      equipment: [],
      lockedSections: [],
      visitorTarget: 2,
    });
  };

  return (
    <div
      className="dialog-backdrop"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <section
        className="dialog-panel"
        role="dialog"
        aria-modal="true"
        aria-labelledby="create-outing-title"
      >
        <div className="dialog-heading">
          <div>
            <p className="eyebrow">New camp plan</p>
            <h2 id="create-outing-title">Create an outing</h2>
          </div>
          <button
            className="icon-button"
            type="button"
            onClick={onClose}
            aria-label="Close"
          >
            <X size={18} />
          </button>
        </div>
        <form className="dialog-form" onSubmit={submit}>
          <label className="field-label">
            Outing name
            <input
              autoFocus
              required
              value={name}
              onChange={(event) => setName(event.target.value)}
              placeholder="e.g. Spring campout"
            />
          </label>
          <label className="field-label">
            Location
            <input
              value={location}
              onChange={(event) => setLocation(event.target.value)}
              placeholder="Campground or meeting place"
            />
          </label>
          <div className="date-fields">
            <label className="field-label">
              Arrive
              <input
                type="date"
                value={startsOn}
                onChange={(event) => setStartsOn(event.target.value)}
              />
            </label>
            <label className="field-label">
              Depart
              <input
                type="date"
                value={endsOn}
                onChange={(event) => setEndsOn(event.target.value)}
              />
            </label>
          </div>
          <div className="dialog-actions">
            <button className="quiet-button" type="button" onClick={onClose}>
              Cancel
            </button>
            <button className="primary-button" type="submit">
              <Plus size={16} /> Create outing
            </button>
          </div>
        </form>
      </section>
    </div>
  );
}

function DeletePersonDialog({
  personName,
  onClose,
  onDelete,
}: {
  personName: string;
  onClose: () => void;
  onDelete: () => void;
}) {
  useEffect(() => {
    const closeOnEscape = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    window.addEventListener("keydown", closeOnEscape);
    return () => window.removeEventListener("keydown", closeOnEscape);
  }, [onClose]);

  return (
    <div
      className="dialog-backdrop"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <section
        className="dialog-panel"
        role="dialog"
        aria-modal="true"
        aria-labelledby="delete-person-title"
      >
        <div className="dialog-heading">
          <div>
            <p className="eyebrow">Remove from unit</p>
            <h2 id="delete-person-title">Delete {personName}?</h2>
          </div>
          <button
            className="icon-button"
            type="button"
            onClick={onClose}
            aria-label="Close"
          >
            <X size={18} />
          </button>
        </div>
        <p className="helper-copy">
          Their name and family links will be removed from every outing.
          Existing duties stay in the plan as unassigned.
        </p>
        <div className="dialog-actions">
          <button className="quiet-button" type="button" onClick={onClose}>
            Cancel
          </button>
          <button className="danger-button" type="button" onClick={onDelete}>
            <Trash2 size={15} /> Delete person
          </button>
        </div>
      </section>
    </div>
  );
}

function DeleteOutingDialog({
  outingName,
  onClose,
  onDelete,
}: {
  outingName: string;
  onClose: () => void;
  onDelete: () => void;
}) {
  useEffect(() => {
    const closeOnEscape = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    window.addEventListener("keydown", closeOnEscape);
    return () => window.removeEventListener("keydown", closeOnEscape);
  }, [onClose]);

  return (
    <div
      className="dialog-backdrop"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <section
        className="dialog-panel"
        role="dialog"
        aria-modal="true"
        aria-labelledby="delete-outing-title"
      >
        <div className="dialog-heading">
          <div>
            <p className="eyebrow">Remove outing</p>
            <h2 id="delete-outing-title">Delete {outingName}?</h2>
          </div>
          <button
            className="icon-button"
            type="button"
            onClick={onClose}
            aria-label="Close"
          >
            <X size={18} />
          </button>
        </div>
        <p className="helper-copy">
          This removes the outing’s meals, patrol assignments, duty roster, and
          equipment plan. It can’t be undone.
        </p>
        <div className="dialog-actions">
          <button className="quiet-button" type="button" onClick={onClose}>
            Cancel
          </button>
          <button className="danger-button" type="button" onClick={onDelete}>
            <Trash2 size={15} /> Delete outing
          </button>
        </div>
      </section>
    </div>
  );
}

type PlannerShellProps = {
  workspace: UnitWorkspace;
  setWorkspace: React.Dispatch<React.SetStateAction<UnitWorkspace>>;
  updateOuting: (outingId: string, update: (outing: Outing) => Outing) => void;
  resetWorkspace: () => void;
  syncState: "local" | "loading" | "saving" | "saved" | "error";
  syncError: string;
  mode: "sample" | "local-import" | "remote";
  memberships?: UnitMembership[];
  selectedUnitId?: string;
  onSwitchUnit?: (unitId: string) => void;
  onSignOut?: () => void;
};

function PlannerShell({
  workspace,
  setWorkspace,
  updateOuting,
  resetWorkspace,
  syncState,
  syncError,
  mode,
  memberships = [],
  selectedUnitId,
  onSwitchUnit,
  onSignOut,
}: PlannerShellProps) {
  const [activeSection, setActiveSection] = useState<SectionId>("overview");
  const [showCreate, setShowCreate] = useState(false);
  const [showImport, setShowImport] = useState(false);
  const [personToDelete, setPersonToDelete] = useState<string | null>(null);
  const [deleteOutingOpen, setDeleteOutingOpen] = useState(false);
  const [importWarnings, setImportWarnings] = useState<string[]>([]);
  const [toast, setToast] = useState("");
  const outing =
    workspace.outings.find((item) => item.id === workspace.activeOutingId) ??
    workspace.outings[0];
  const issues = useMemo(
    () => getPlanningIssues(workspace, outing),
    [workspace, outing],
  );
  const section =
    sections.find((item) => item.id === activeSection) ?? sections[0];

  const createOuting = (newOuting: Outing) => {
    const outingWithTemplates: Outing = {
      ...newOuting,
      dutyRoles: (workspace.dutyRoleTemplates ?? []).map((role) => ({
        ...role,
        peopleCountByPatrolId: undefined,
      })),
      equipment: (workspace.equipmentTemplates ?? [])
        .filter((item) => item.scope === "troop")
        .map((item) => ({
          id: crypto.randomUUID(),
          name: item.name,
          patrolId: null,
          provided: item.provided,
          assigneeId: null,
        })),
    };
    setWorkspace((current) => ({
      ...current,
      outings: [...current.outings, outingWithTemplates],
      activeOutingId: outingWithTemplates.id,
    }));
    setShowCreate(false);
    setActiveSection("people");
  };
  const updatePeople = (people: typeof workspace.people) =>
    setWorkspace((current) => ({ ...current, people }));
  const addPerson = (person: (typeof workspace.people)[number]) =>
    setWorkspace((current) => ({
      ...current,
      people: [...current.people, person],
    }));
  const updateOutingField = (updated: Outing) =>
    updateOuting(outing.id, () => updated);
  const regenerate = () => {
    updateOuting(outing.id, (current) =>
      generateSuggestions(current, workspace.people),
    );
    setToast(
      "Unlocked assignments regenerated. Locked items were left as they were.",
    );
    window.setTimeout(() => setToast(""), 3500);
  };
  const importWorkspace = (result: SheetImportResult) => {
    setWorkspace({
      ...result.workspace,
      unitName:
        mode === "remote" ? workspace.unitName : result.workspace.unitName,
      dataOrigin: mode === "remote" ? "remote" : "local-import",
    });
    setImportWarnings(result.warnings);
    setShowImport(false);
    setActiveSection("patrols");
  };
  const deletePerson = () => {
    const personId = personToDelete;
    if (!personId) return;
    setWorkspace((current) => deletePersonFromWorkspace(current, personId));
    setPersonToDelete(null);
  };
  const deleteOuting = () => {
    const remaining = workspace.outings.filter((item) => item.id !== outing.id);
    const nextOutings = remaining.length ? remaining : [createEmptyOuting()];
    setWorkspace((current) => ({
      ...current,
      outings: nextOutings,
      activeOutingId: nextOutings[0].id,
    }));
    setDeleteOutingOpen(false);
    setActiveSection("overview");
  };
  const downloadLocalBackup = () => {
    if (mode === "remote") return;
    const backup = new Blob(
      [
        JSON.stringify(
          {
            format: "outpost-local-backup",
            version: 1,
            exportedAt: new Date().toISOString(),
            workspace,
          },
          null,
          2,
        ),
      ],
      { type: "application/json" },
    );
    const url = URL.createObjectURL(backup);
    const link = document.createElement("a");
    link.href = url;
    link.download = `outpost-backup-${new Date().toISOString().slice(0, 10)}.json`;
    link.click();
    URL.revokeObjectURL(url);
  };
  const restoreLocalBackup = async (file: File) => {
    if (mode === "remote") return;
    try {
      const backup = JSON.parse(await file.text()) as {
        format?: string;
        version?: number;
        workspace?: UnitWorkspace;
      };
      if (
        backup.format !== "outpost-local-backup" ||
        backup.version !== 1 ||
        !backup.workspace?.people ||
        !backup.workspace.outings?.length
      )
        throw new Error("This is not a supported Outpost backup.");
      if (
        !window.confirm(
          "Replace the current browser workspace with this backup?",
        )
      )
        return;
      setWorkspace(backup.workspace);
      setImportWarnings([
        "Local backup restored. This data is stored in this browser only.",
      ]);
      setActiveSection("overview");
    } catch (error) {
      setToast(
        error instanceof Error
          ? error.message
          : "Unable to read this Outpost backup.",
      );
      window.setTimeout(() => setToast(""), 4000);
    }
  };

  return (
    <div className="app-layout">
      <aside className="side-rail">
        <a
          className="brand-lockup"
          href="#overview"
          onClick={() => setActiveSection("overview")}
        >
          <img src="/icons/outpost.svg" alt="" />
          <span>
            <b>Outpost</b>
            <small>Scout outing planner</small>
          </span>
        </a>
        <div className="unit-switcher">
          <span className="unit-mark">{workspace.unitName.slice(0, 1)}</span>
          <span>
            <b>{workspace.unitName}</b>
            <small>
              {mode === "remote"
                ? "Authorized unit"
                : mode === "local-import"
                  ? "Local import"
                  : "Sample workspace"}
            </small>
          </span>
        </div>
        <nav className="primary-nav" aria-label="Planning sections">
          {sections.map((item) => (
            <button
              key={item.id}
              className={
                activeSection === item.id ? "nav-item active" : "nav-item"
              }
              type="button"
              onClick={() => setActiveSection(item.id)}
            >
              <item.icon size={18} strokeWidth={1.8} />
              <span>{item.label}</span>
              {item.id === "overview" && issues.length > 0 && (
                <span className="nav-count">
                  {issues.length > 99 ? "99+" : issues.length}
                </span>
              )}
            </button>
          ))}
        </nav>
        <div className="side-footer">
          {mode === "remote" ? (
            <>
              <div className="demo-chip sync-chip">
                <span />
                {syncState === "saving"
                  ? "Saving changes"
                  : syncState === "error"
                    ? "Sync needs attention"
                    : "Private unit workspace"}
              </div>
              {syncError && <p>{syncError}</p>}
              {memberships.length > 1 && (
                <label className="unit-picker-label">
                  <span className="sr-only">Switch unit</span>
                  <select
                    value={selectedUnitId}
                    onChange={(event) => onSwitchUnit?.(event.target.value)}
                  >
                    {memberships.map((membership) => {
                      const unit = Array.isArray(membership.units)
                        ? membership.units[0]
                        : membership.units;
                      return (
                        <option
                          value={membership.unit_id}
                          key={membership.unit_id}
                        >
                          {unit?.name ?? "Unit"}
                        </option>
                      );
                    })}
                  </select>
                </label>
              )}
              <button className="side-reset" type="button" onClick={onSignOut}>
                Sign out
              </button>
            </>
          ) : (
            <>
              <div className="demo-chip">
                <span />
                {mode === "local-import"
                  ? "Imported on this device"
                  : "Sample data only"}
              </div>
              <p>
                {mode === "local-import"
                  ? "This roster stays in this browser. Sign-in is not connected yet."
                  : "Keep this workspace fictitious until secure sign-in is connected."}
              </p>
              <button
                className="side-reset backup-button"
                type="button"
                onClick={downloadLocalBackup}
              >
                <Download size={14} /> Download local backup
              </button>
              <button
                className="side-reset"
                type="button"
                onClick={resetWorkspace}
              >
                Reset sample workspace
              </button>
            </>
          )}
        </div>
      </aside>

      <div className="main-column">
        <header className="topbar">
          <div className="breadcrumb">
            <span>{workspace.unitName}</span>
            <span className="breadcrumb-divider">/</span>
            <select
              value={outing.id}
              onChange={(event) =>
                setWorkspace((current) => ({
                  ...current,
                  activeOutingId: event.target.value,
                }))
              }
              aria-label="Select outing"
            >
              {workspace.outings.map((item) => (
                <option key={item.id} value={item.id}>
                  {item.name}
                </option>
              ))}
            </select>
          </div>
          <div className="topbar-actions">
            {mode === "remote" && memberships.length > 1 && (
              <label className="topbar-unit-picker">
                <span className="sr-only">Switch unit</span>
                <select
                  value={selectedUnitId}
                  onChange={(event) => onSwitchUnit?.(event.target.value)}
                >
                  {memberships.map((membership) => {
                    const unit = Array.isArray(membership.units)
                      ? membership.units[0]
                      : membership.units;
                    return (
                      <option
                        value={membership.unit_id}
                        key={membership.unit_id}
                      >
                        {unit?.name ?? "Unit"}
                      </option>
                    );
                  })}
                </select>
              </label>
            )}
            {mode !== "remote" && (
              <button
                className="quiet-button import-button"
                type="button"
                aria-label="Import sheets"
                onClick={() => setShowImport(true)}
              >
                <span>Import sheets</span>
              </button>
            )}
            <button
              className="quiet-button delete-outing-button"
              type="button"
              aria-label={`Delete ${outing.name}`}
              title="Delete outing"
              onClick={() => setDeleteOutingOpen(true)}
            >
              <Trash2 size={15} />
            </button>
            <button
              className="quiet-button create-button"
              type="button"
              aria-label="New outing"
              onClick={() => setShowCreate(true)}
            >
              <Plus size={16} />
              <span>New outing</span>
            </button>
            <InstallControl />
          </div>
        </header>
        <main className="page-content">
          {mode === "remote" ? (
            <div className="demo-warning synced-warning">
              <AlertCircle size={16} />
              <span>
                <strong>
                  {syncState === "saved"
                    ? "Unit workspace synced"
                    : syncState === "saving"
                      ? "Saving changes"
                      : syncState === "error"
                        ? "Workspace sync error"
                        : "Loading unit workspace"}
                </strong>{" "}
                · Only leaders with this unit’s access can open its roster.
              </span>
            </div>
          ) : workspace.dataOrigin === "local-import" ? (
            <div className="demo-warning imported-warning">
              <AlertCircle size={16} />
              <span>
                <strong>Local-only import</strong> · This real roster is stored
                only in this browser. Don’t share this device or export names to
                a public repo.
              </span>
            </div>
          ) : (
            <div className="demo-warning">
              <AlertCircle size={16} />
              <span>
                <strong>Demo mode</strong> · Data is saved only in this browser.
                Don’t enter real Scout or family information.
              </span>
            </div>
          )}
          {importWarnings.length > 0 && (
            <div className="import-warnings app-import-notes">
              {importWarnings.map((warning) => (
                <p key={warning}>{warning}</p>
              ))}
              <button
                className="text-button"
                type="button"
                onClick={() => setImportWarnings([])}
              >
                Dismiss
              </button>
            </div>
          )}
          <div className="page-heading">
            <div>
              <p className="eyebrow">
                {section.id === "overview"
                  ? "Plan together · Let youth lead"
                  : `${outing.name} · ${workspace.unitName}`}
              </p>
              <h1>{section.title}</h1>
              <p>{section.description}</p>
            </div>
            <div className="date-summary">
              <CalendarDays size={16} />
              <span>
                {outing.startsOn || "Date TBD"}
                {outing.endsOn && outing.endsOn !== outing.startsOn
                  ? ` – ${outing.endsOn}`
                  : ""}
              </span>
            </div>
          </div>
          {outing.description && (
            <p className="outing-note">
              <AlertCircle size={15} />
              {outing.description}
            </p>
          )}

          {activeSection === "overview" && (
            <OverviewPanel
              workspace={workspace}
              outing={outing}
              onOutingChange={updateOutingField}
              issues={issues}
              onNavigate={(target) => setActiveSection(target as SectionId)}
            />
          )}
          {activeSection === "people" && (
            <PeoplePanel
              workspace={workspace}
              outing={outing}
              onOutingChange={updateOutingField}
              onAddPerson={addPerson}
              onPeopleChange={updatePeople}
              onRemovePerson={setPersonToDelete}
              onDownloadBackup={downloadLocalBackup}
              onRestoreBackup={restoreLocalBackup}
              allowLocalBackup={mode !== "remote"}
            />
          )}
          {activeSection === "patrols" && (
            <PatrolsPanel
              workspace={workspace}
              outing={outing}
              onOutingChange={updateOutingField}
            />
          )}
          {activeSection === "meals" && (
            <MealsPanel
              workspace={workspace}
              outing={outing}
              onOutingChange={updateOutingField}
            />
          )}
          {activeSection === "duties" && (
            <DutiesPanel
              workspace={workspace}
              outing={outing}
              onOutingChange={updateOutingField}
              onWorkspaceChange={setWorkspace}
              onGenerate={regenerate}
            />
          )}
          {activeSection === "latrines" && (
            <LatrinePanel
              workspace={workspace}
              outing={outing}
              onOutingChange={updateOutingField}
              onGenerate={regenerate}
            />
          )}
          {activeSection === "equipment" && (
            <EquipmentPanel
              workspace={workspace}
              outing={outing}
              onOutingChange={updateOutingField}
              onWorkspaceChange={setWorkspace}
            />
          )}
          {activeSection === "plan" && (
            <PlanPanel workspace={workspace} outing={outing} issues={issues} />
          )}
        </main>
      </div>

      <nav className="mobile-nav" aria-label="Planning sections">
        {sections.map((item) => (
          <button
            key={item.id}
            type="button"
            className={
              activeSection === item.id
                ? "mobile-nav-item active"
                : "mobile-nav-item"
            }
            onClick={() => setActiveSection(item.id)}
          >
            <item.icon size={18} />
            <span>{item.label}</span>
          </button>
        ))}
      </nav>
      {showCreate && (
        <CreateOutingDialog
          onClose={() => setShowCreate(false)}
          onCreate={createOuting}
        />
      )}
      {showImport && (
        <SheetsImportWizard
          storageMode={mode === "remote" ? "remote" : "local"}
          onClose={() => setShowImport(false)}
          onImport={importWorkspace}
        />
      )}
      {personToDelete && (
        <DeletePersonDialog
          personName={
            workspace.people.find((person) => person.id === personToDelete)
              ?.name ?? "this person"
          }
          onClose={() => setPersonToDelete(null)}
          onDelete={deletePerson}
        />
      )}
      {deleteOutingOpen && (
        <DeleteOutingDialog
          outingName={outing.name}
          onClose={() => setDeleteOutingOpen(false)}
          onDelete={deleteOuting}
        />
      )}
      {toast && (
        <div className="toast-message" role="status">
          {toast}
        </div>
      )}
    </div>
  );
}

function LocalApp() {
  const store = useWorkspace();
  const mode =
    store.workspace.dataOrigin === "local-import" ? "local-import" : "sample";
  return <PlannerShell {...store} syncError="" mode={mode} />;
}

function ConnectedApp() {
  const auth = useSupabaseAuth();
  const [memberships, setMemberships] = useState<UnitMembership[]>([]);
  const [membershipLoading, setMembershipLoading] = useState(true);
  const [membershipError, setMembershipError] = useState("");
  const [selectedUnitId, setSelectedUnitId] = useState("");

  useEffect(() => {
    if (!auth.client || !auth.session) {
      setMemberships([]);
      setSelectedUnitId("");
      setMembershipLoading(false);
      return;
    }
    let active = true;
    setMembershipLoading(true);
    void fetchUnitMemberships(auth.client, auth.session.user.id)
      .then((rows) => {
        if (!active) return;
        setMemberships(rows);
        setSelectedUnitId((current) =>
          rows.some((row) => row.unit_id === current)
            ? current
            : (rows[0]?.unit_id ?? ""),
        );
        setMembershipError("");
        setMembershipLoading(false);
      })
      .catch((error: unknown) => {
        if (!active) return;
        setMembershipError(
          error instanceof Error
            ? error.message
            : "Unable to read unit access.",
        );
        setMembershipLoading(false);
      });
    return () => {
      active = false;
    };
  }, [auth.client, auth.session?.user.id]);

  const membership = memberships.find((row) => row.unit_id === selectedUnitId);
  const unitRecord = Array.isArray(membership?.units)
    ? membership?.units[0]
    : membership?.units;
  const remote =
    auth.client && membership
      ? {
          client: auth.client,
          unitId: membership.unit_id,
          unitName: unitRecord?.name ?? "Unit workspace",
        }
      : undefined;
  const store = useWorkspace(remote);

  if (!supabaseConfigured || !auth.client) return <LocalApp />;
  if (
    auth.loading ||
    (auth.session && membershipLoading) ||
    (auth.session && membership && store.syncState === "loading")
  )
    return <LoadingScreen />;
  if (!auth.session)
    return (
      <GoogleSignInScreen
        onSignIn={() => void auth.signInWithGoogle()}
        error={auth.error}
      />
    );
  if (!memberships.length || membershipError)
    return (
      <NoUnitAccessScreen
        email={auth.session.user.email ?? ""}
        error={membershipError}
        onSignOut={() => void auth.signOut()}
      />
    );
  if (store.syncState === "error")
    return (
      <WorkspaceErrorScreen
        error={store.syncError}
        onSignOut={() => void auth.signOut()}
      />
    );
  if (!store.isRemoteReady) return <LoadingScreen />;

  return (
    <PlannerShell
      workspace={store.workspace}
      setWorkspace={store.setWorkspace}
      updateOuting={store.updateOuting}
      resetWorkspace={store.resetWorkspace}
      syncState={store.syncState}
      syncError={store.syncError}
      mode="remote"
      memberships={memberships}
      selectedUnitId={selectedUnitId}
      onSwitchUnit={setSelectedUnitId}
      onSignOut={() => void auth.signOut()}
    />
  );
}

export default function App() {
  if (supabaseConfigIncomplete) return <ConfigurationErrorScreen />;
  return supabaseConfigured ? <ConnectedApp /> : <LocalApp />;
}

function ConfigurationErrorScreen() {
  return (
    <main className="access-screen">
      <section className="access-card">
        <img src="/icons/outpost.svg" alt="" />
        <p className="eyebrow">Setup needed</p>
        <h1>Supabase configuration is incomplete</h1>
        <p>
          Set both <code>VITE_SUPABASE_URL</code> and{" "}
          <code>VITE_SUPABASE_ANON_KEY</code> in your local environment. The app
          will not fall back to local roster mode when only one is present.
        </p>
      </section>
    </main>
  );
}
