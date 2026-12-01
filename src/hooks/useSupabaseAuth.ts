import { useEffect, useState } from "react";
import type { Session, SupabaseClient } from "@supabase/supabase-js";
import { getSupabaseClient } from "../lib/supabase";

export type UnitMembership = {
  unit_id: string;
  role: "owner" | "leader";
  units: { name: string } | { name: string }[];
};

export function useSupabaseAuth() {
  const client = getSupabaseClient();
  const [session, setSession] = useState<Session | null>(null);
  const [loading, setLoading] = useState(Boolean(client));
  const [error, setError] = useState("");

  useEffect(() => {
    if (!client) return;
    let mounted = true;
    void client.auth.getSession().then(({ data, error: sessionError }) => {
      if (!mounted) return;
      if (sessionError) setError(sessionError.message);
      setSession(data.session);
      setLoading(false);
    });
    const {
      data: { subscription },
    } = client.auth.onAuthStateChange((_event, nextSession) => {
      setSession(nextSession);
      setLoading(false);
      setError("");
    });
    return () => {
      mounted = false;
      subscription.unsubscribe();
    };
  }, [client]);

  const signInWithGoogle = async () => {
    if (!client) return;
    const { error: signInError } = await client.auth.signInWithOAuth({
      provider: "google",
      options: { redirectTo: window.location.origin },
    });
    if (signInError) setError(signInError.message);
  };

  const signOut = async () => {
    if (!client) return;
    const { error: signOutError } = await client.auth.signOut();
    if (signOutError) setError(signOutError.message);
  };

  return { client, session, loading, error, signInWithGoogle, signOut };
}

export async function fetchUnitMemberships(
  client: SupabaseClient,
  userId: string,
) {
  const { data, error } = await client
    .from("unit_memberships")
    .select("unit_id, role, units(name)")
    .eq("user_id", userId);
  if (error) throw error;
  return (data ?? []) as unknown as UnitMembership[];
}
