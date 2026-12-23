// ---- Supabase project connection (public site) ----
// Same project/key as admin/js/supabaseClient.js. Safe to expose client-side:
// the `inquiries` table only grants anonymous INSERT via Row Level Security —
// no read/update/delete — so this key can't be used to see or change data.
const SUPABASE_URL = 'https://kmuumscddwxivgaqkpku.supabase.co';
const SUPABASE_PUBLISHABLE_KEY = 'sb_publishable_NM1PHH4ARvHLfGp00ISDqA_dC_zZX3n';

// If Supabase sends a password-reset link to the site root, hand it on to /admin,
// which has the form for it.
if (/[#&](type=recovery|error_code=)/.test(location.hash)) {
  location.replace('/admin/' + location.hash);
}

const sb = supabase.createClient(SUPABASE_URL, SUPABASE_PUBLISHABLE_KEY);
