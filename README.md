# Amministrazione supermercato

Gestionale web per corrispettivi giornalieri, cassa, fatture fornitori (con import XML FatturaPA), distinte di pagamento, Banca e BancoPosta, riepilogo mensile e grafici.

- **index.html**: l'applicazione (un'unica pagina).
- **config.js**: indirizzo e chiave pubblica del progetto Supabase.
- **tabelle.sql**: script da eseguire una volta in Supabase (SQL Editor) per creare la tabella dei dati.

## Messa in funzione
1. Supabase → SQL Editor: incolla `tabelle.sql` e premi Run.
2. Supabase → Authentication: crea gli utenti (email e password) e **disattiva la registrazione di nuovi utenti**, così solo gli utenti creati da te possono entrare.
3. Inserisci URL e chiave pubblica in `config.js`.
4. GitHub → Settings → Pages → Deploy from a branch → `main` / root → Save.

L'app sarà su `https://giorgiocalabrese-bit.github.io/Supermercato-/`.

## Backup
Impostazioni → Backup → *Scarica backup*. Lo stesso pulsante *Ripristina da backup* importa anche il backup scaricato dall'artefatto su claude.ai.
