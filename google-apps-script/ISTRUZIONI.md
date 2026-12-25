# Collegare il calendario del sito a Google Fogli

Una volta fatto, Laura gestisce gli orari da un foglio Google (anche dal telefono) e:

- il sito mostra solo gli orari liberi;
- quando una cliente prenota, l'orario diventa "prenotato" e sparisce dal sito per tutti;
- la richiesta finisce nel foglio "Prenotazioni";
- partono due email dal Gmail dell'account che pubblica lo script: una a Laura, una di riepilogo alla cliente.

Conviene fare tutto **dall'account Google di Laura**, così le email partono da lei.

## 1. Crea il foglio
1. Vai su sheets.google.com e crea un foglio vuoto. Chiamalo per esempio "Le unghie di Laura – agenda".
2. Menu **Estensioni → Apps Script**.

## 2. Incolla lo script
1. Nell'editor che si apre, cancella tutto quello che c'è nel file `Codice.gs`.
2. Incolla tutto il contenuto del file `Codice.gs` di questa cartella e premi **Salva** (icona del dischetto).
3. In alto, nel menu a tendina delle funzioni, scegli **setup** e premi **Esegui**.
4. Google chiede l'autorizzazione: **Rivedi autorizzazioni → scegli l'account → Avanzate → Vai al progetto (non sicuro) → Consenti**.
   È normale: lo script è tuo e Google lo segnala solo perché non è stato verificato da loro.
5. Torna al foglio: ora ci sono le schede **Disponibilità** e **Prenotazioni**.

## 3. Pubblica lo script
1. Nell'editor Apps Script: **Esegui il deployment → Nuovo deployment**.
2. Icona dell'ingranaggio → tipo **App web**.
3. **Esegui come: Me**. **Chi ha accesso: Chiunque**.
4. **Esegui il deployment** e copia l'**URL dell'app web** (finisce con `/exec`).
5. Manda quell'URL a Claude: lo inserisce nel sito e lo ripubblica.

## Come lo usa Laura ogni giorno
Nella scheda **Disponibilità** una riga per ogni orario libero:

| Giorno | Ora | Stato |
|---|---|---|
| 12/11/2026 | 9:30 | libero |
| 12/11/2026 | 15:00 | libero |

- Quando una cliente prenota, lo **Stato** diventa `prenotato` da solo.
- Se Laura non può confermare un appuntamento, rimette `libero` e l'orario torna sul sito.
- Gli orari passati spariscono da soli dal sito; le righe vecchie si possono cancellare quando si vuole.
- Il sito si aggiorna entro un paio di minuti.

## Note
- Il foglio resta privato: il sito riceve solo giorni e orari liberi.
- Se in futuro si modifica lo script, bisogna fare **Esegui il deployment → Gestisci deployment → Modifica → Nuova versione**, così l'URL resta lo stesso.
- Gmail gratuito permette circa 100 email al giorno inviate da script: per un'attività come questa è più che sufficiente.

# Tessera fedeltà

Con lo script aggiornato il foglio gestisce anche la tessera fedeltà delle clienti (pagina `tessera.html` del sito).

## Aggiornare lo script (una volta sola)
1. Nel foglio: **Estensioni → Apps Script**.
2. Cancella tutto il contenuto di `Codice.gs`, incolla quello nuovo e premi **Salva**.
3. Nel menu a tendina delle funzioni scegli **setupTessere** e premi **Esegui** (se chiede di nuovo l'autorizzazione, dai il consenso come la prima volta: ora lo script deve anche poter mandare le notifiche).
4. **Esegui il deployment → Gestisci deployment → matita (Modifica) → Versione: Nuova versione → Esegui il deployment**. L'URL resta lo stesso.
5. Ricarica il foglio: in alto compare il menu **💅 Tessera**. Scegli **Imposta il codice segreto delle notifiche…** e incolla il codice che ti dà Andrea.

## Come si usa
- Scheda **Impostazioni tessera**: quanti timbri servono per il premio e qual è il premio. Le clienti lo vedono sulla loro tessera.
- Scheda **Tessere**: una riga per cliente. Dopo un appuntamento, aumenta di 1 il numero in **Timbri** (la cliente ti mostra il codice sulla sua tessera). Quando le dai il premio, rimetti **Timbri** a 0 e aumenta **Premi ricevuti**.
- Non toccare la colonna **Notifiche**: la riempie il sito quando la cliente attiva gli avvisi.
- Menu **💅 Tessera → Manda un avviso**: scrivi il messaggio e arriva sul telefono di chi ha attivato le notifiche e accettato gli avvisi.
- Menu **💅 Tessera → Avvisa: ci sono nuove date libere**: messaggio già pronto, da usare quando aggiungi orari.
- Il sito vede solo nome di battesimo e timbri: il telefono resta nel foglio.

# Recensioni

Con lo script aggiornato le clienti possono lasciare una recensione dal sito. Laura decide quali pubblicare.

## Aggiornare lo script (una volta sola)
1. Dal computer, nel foglio: **Estensioni → Apps Script**.
2. Cancella tutto il contenuto di `Codice.gs`, incolla quello nuovo e premi **Salva**.
3. Nel menu a tendina delle funzioni scegli **setupRecensioni** e premi **Esegui**: nel foglio compare la scheda **Recensioni**.
4. **Esegui il deployment → Gestisci deployment → matita (Modifica) → Versione: Nuova versione → Esegui il deployment**. Non scegliere "Nuovo deployment": l'indirizzo cambierebbe e il sito non lo troverebbe più.

## Come si usa
- Quando arriva una recensione, Laura riceve un'email e trova una riga nuova nella scheda **Recensioni**.
- Colonna **Pubblica**: scegliendo `sì` la recensione compare sul sito entro un paio di minuti; con `no`, o lasciandola vuota, non si vede.
- Sul sito compaiono voto, testo, iniziale del nome e mese. Nome e cognome restano nel foglio.
- Prima di pubblicare va controllato che chi scrive sia davvero una cliente (il sito lo dichiara). Il testo non va modificato e non vanno scartate le recensioni solo perché critiche.
