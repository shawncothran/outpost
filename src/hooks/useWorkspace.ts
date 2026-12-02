import { useEffect, useRef, useState } from "react";
import type { SupabaseClient } from "@supabase/supabase-js";
import { createEmptyWorkspace } from "../domain/emptyWorkspace";
import { createSampleWorkspace } from "../domain/sampleWorkspace";
import type { Outing, Person, UnitWorkspace } from "../domain/model";

const STORAGE_KEY = "outpost:sample-workspace:v1";

function migrateWorkspace(workspace: UnitWorkspace): UnitWorkspace {
  return {
    ...workspace,
    outings: workspace.outings.map((outing) => {
      const legacy = outing as Outing & { excludedStaffIds?: string[] };
      const { excludedStaffIds = [], ...current } = legacy;
      return {
        ...current,
        dutyExemptPersonIds: [
          ...new Set([
            ...(current.dutyExemptPersonIds ?? []),
            ...excludedStaffIds,
          ]),
        ],
      };
    }),
  };
}

function loadWorkspace(): UnitWorkspace {
  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      const workspace = JSON.parse(saved) as UnitWorkspace;
      if (workspace.people && workspace.outings?.length)
        return migrateWorkspace(workspace);
    }
  } catch {
    try {
      localStorage.removeItem(STORAGE_KEY);
    } catch {
      return createSampleWorkspace();
    }
  }
  return createSampleWorkspace();
}

type RemoteUnit = { client: SupabaseClient; unitId: string; unitName: string };
type SyncState = "local" | "loading" | "saving" | "saved" | "error";
type RemoteSnapshot = { roster: string; outings: Record<string, string> };

export function useWorkspace(remote?: RemoteUnit) {
  const [workspace, setWorkspace] = useState<UnitWorkspace>(loadWorkspace);
  const [syncState, setSyncState] = useState<SyncState>(
    remote ? "loading" : "local",
  );
  const [loadedUnitId, setLoadedUnitId] = useState<string | null>(null);
  const [syncError, setSyncError] = useState("");
  const syncedSnapshots = useRef<Record<string, RemoteSnapshot>>({});

  useEffect(() => {
    if (!remote) {
      setWorkspace(loadWorkspace());
      setLoadedUnitId(null);
      setSyncState("local");
      return;
    }
    let active = true;
    setSyncState("loading");
    setSyncError("");
    void Promise.all([
      remote.client
        .from("unit_rosters")
        .select("payload")
        .eq("unit_id", remote.unitId)
        .maybeSingle(),
      remote.client
        .from("outing_plans")
        .select("outing_id, payload")
        .eq("unit_id", remote.unitId),
    ]).then(([rosterResult, outingsResult]) => {
      if (!active) return;
      if (rosterResult.error || outingsResult.error) {
        setSyncError(
          rosterResult.error?.message ??
            outingsResult.error?.message ??
            "Unable to read the unit workspace.",
        );
        setSyncState("error");
        return;
      }
      const rosterPayload = rosterResult.data?.payload as
        | {
            people?: Person[];
            activeOutingId?: string;
            dutyRoleTemplates?: UnitWorkspace["dutyRoleTemplates"];
            equipmentTemplates?: UnitWorkspace["equipmentTemplates"];
          }
        | undefined;
      const outings = (outingsResult.data ?? []).map(
        (row) =>
          migrateWorkspace({
            unitName: remote.unitName,
            people: [],
            outings: [row.payload as Outing],
            activeOutingId: (row.payload as Outing).id,
          }).outings[0],
      );
      const loaded =
        rosterResult.data || outings.length
          ? {
              unitName: remote.unitName,
              dataOrigin: "remote" as const,
              people: rosterPayload?.people ?? [],
              dutyRoleTemplates: rosterPayload?.dutyRoleTemplates ?? [],
              equipmentTemplates: rosterPayload?.equipmentTemplates ?? [],
              outings,
              activeOutingId: outings.some(
                (outing) => outing.id === rosterPayload?.activeOutingId,
              )
                ? (rosterPayload?.activeOutingId ?? outings[0]?.id ?? "")
                : (outings[0]?.id ?? ""),
            }
          : createEmptyWorkspace(remote.unitName);
      syncedSnapshots.current[remote.unitId] = {
        roster: rosterResult.data
          ? JSON.stringify({
              unitName: loaded.unitName,
              people: loaded.people,
              activeOutingId: loaded.activeOutingId,
            })
          : "",
        outings: Object.fromEntries(
          loaded.outings.map((outing) => [outing.id, JSON.stringify(outing)]),
        ),
      };
      setWorkspace(loaded);
      setLoadedUnitId(remote.unitId);
      setSyncState("saved");
    });
    return () => {
      active = false;
    };
  }, [remote?.unitId, remote?.unitName, remote?.client]);

  useEffect(() => {
    if (remote) {
      if (loadedUnitId !== remote.unitId) return;
      const previous = syncedSnapshots.current[remote.unitId] ?? {
        roster: "",
        outings: {},
      };
      const rosterPayload = {
        unitName: remote.unitName,
        people: workspace.people,
        dutyRoleTemplates: workspace.dutyRoleTemplates ?? [],
        equipmentTemplates: workspace.equipmentTemplates ?? [],
        activeOutingId: workspace.activeOutingId,
      };
      const rosterSnapshot = JSON.stringify(rosterPayload);
      const currentOutingSnapshots = Object.fromEntries(
        workspace.outings.map((outing) => [outing.id, JSON.stringify(outing)]),
      );
      const changedOutings = workspace.outings.filter(
        (outing) =>
          previous.outings[outing.id] !== currentOutingSnapshots[outing.id],
      );
      const deletedOutingIds = Object.keys(previous.outings).filter(
        (outingId) => !currentOutingSnapshots[outingId],
      );
      const rosterChanged = previous.roster !== rosterSnapshot;
      if (!rosterChanged && !changedOutings.length && !deletedOutingIds.length)
        return;
      setSyncState("saving");
      const timeout = window.setTimeout(() => {
        void (async () => {
          try {
            if (rosterChanged) {
              const { error } = await remote.client.from("unit_rosters").upsert(
                {
                  unit_id: remote.unitId,
                  payload: rosterPayload,
                  updated_at: new Date().toISOString(),
                },
                { onConflict: "unit_id" },
              );
              if (error) throw error;
            }
            for (const outing of changedOutings) {
              const { error } = await remote.client.from("outing_plans").upsert(
                {
                  unit_id: remote.unitId,
                  outing_id: outing.id,
                  payload: outing,
                  updated_at: new Date().toISOString(),
                },
                { onConflict: "unit_id,outing_id" },
              );
              if (error) throw error;
            }
            if (deletedOutingIds.length) {
              const { error } = await remote.client
                .from("outing_plans")
                .delete()
                .eq("unit_id", remote.unitId)
                .in("outing_id", deletedOutingIds);
              if (error) throw error;
            }
            syncedSnapshots.current[remote.unitId] = {
              roster: rosterSnapshot,
              outings: currentOutingSnapshots,
            };
            setSyncError("");
            setSyncState("saved");
          } catch (error) {
            setSyncError(
              error instanceof Error
                ? error.message
                : "Unable to save this unit workspace.",
            );
            setSyncState("error");
          }
        })();
      }, 500);
      return () => window.clearTimeout(timeout);
    }
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(workspace));
    } catch {
      // Private browsing or a full device can disable browser storage.
    }
  }, [
    workspace,
    remote?.unitId,
    remote?.unitName,
    remote?.client,
    loadedUnitId,
  ]);

  const updateOuting = (
    outingId: string,
    update: (outing: Outing) => Outing,
  ) => {
    setWorkspace((current) => ({
      ...current,
      outings: current.outings.map((outing) =>
        outing.id === outingId ? update(outing) : outing,
      ),
    }));
  };

  const resetWorkspace = () => {
    if (remote) {
      setWorkspace(createEmptyWorkspace(remote.unitName));
      return;
    }
    try {
      localStorage.removeItem(STORAGE_KEY);
    } catch {
      // Storage may be disabled in private browsing.
    }
    setWorkspace(createSampleWorkspace());
  };

  return {
    workspace,
    setWorkspace,
    updateOuting,
    resetWorkspace,
    syncState,
    syncError,
    isRemoteReady: !remote || loadedUnitId === remote.unitId,
  };
}
