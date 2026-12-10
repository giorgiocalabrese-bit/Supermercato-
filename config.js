// Collegamento al database Supabase.
// Trovi questi due valori nel progetto Supabase: Project Settings → API (oppure pulsante "Connect").
// La chiave da usare è quella PUBBLICA ("anon" / "publishable"): può stare in questo file.
// NON inserire mai qui la chiave "service_role" / "secret" né la password del database.
window.SUPABASE_CONFIG = {
  url: "INSERISCI_PROJECT_URL",      // es. https://abcdefgh.supabase.co
  anonKey: "INSERISCI_CHIAVE_ANON"   // inizia con eyJ... oppure sb_publishable_...
};
