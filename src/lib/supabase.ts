import { createClient, type SupabaseClient } from "@supabase/supabase-js";

const supabaseUrl = import.meta.env.VITE_SUPABASE_URL;
const supabaseAnonKey = import.meta.env.VITE_SUPABASE_ANON_KEY;

export const supabaseConfigured = Boolean(supabaseUrl && supabaseAnonKey);
export const supabaseConfigIncomplete = Boolean(
  (supabaseUrl && !supabaseAnonKey) || (!supabaseUrl && supabaseAnonKey),
);

let client: SupabaseClient | null = null;

export function getSupabaseClient() {
  if (!supabaseConfigured) return null;
  if (!client)
    client = createClient(supabaseUrl, supabaseAnonKey, {
      auth: {
        autoRefreshToken: true,
        persistSession: true,
        detectSessionInUrl: true,
      },
    });
  return client;
}
