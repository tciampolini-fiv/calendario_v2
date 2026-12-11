# Calendario 2027

Il branch `calendario-2027` contiene lo script del Calendario. Ogni scheda evento è un file Google Fogli nella cartella dell'evento. I fogli `Modello · …` del Calendario sono la fonte delle schede operative.

## Prima installazione

1. Fai il pull di questo branch nel progetto Apps Script del Calendario 2027.
2. Crea un Google Fogli vuoto denominato **Modello Scheda evento 2027**. In Estensioni → Apps Script incolla il codice presentato sotto e salva. Il file va usato come modello, perché la copia del file porta con sé lo script associato.
3. Nel progetto Apps Script del **Calendario**, distribuisci una **app web** che esegue come **utente che accede**. Limita l'accesso all'organizzazione e autorizza solo gli operatori che hanno accesso al Calendario e alle schede. L'app web espone il comando avviato dalla scheda e rifiuta i file non registrati.
4. Riapri il Calendario. Esegui **Calendario 2027 → Configura modello e sincronizzazione** con il link al file modello. Questa operazione installa il trigger di cinque minuti per l'account che la esegue. Configuralo una sola volta dall'account operativo. Dopo aggiornamenti al codice della web app, aggiorna la versione del deployment esistente. La spunta in **Documenti** usa il trigger del Calendario, che esegue il codice salvato nel progetto.
5. Seleziona un evento. **Genera cartella e scheda evento** può riusare i link già presenti, o cercare per nome nella posizione attesa. Per risorse con nomi diversi o omonimi, collega direttamente la cartella e/o la scheda nella riga prima di eseguire il comando.

Le nuove cartelle usano la cartella Drive **2027**. Il codice riusa la classificazione 2026 per Allenamenti e regate (suddivisi per classe), Test fisici, Riunioni e missioni e Foil Academy.

Il menu di una scheda nuova compare dopo aver aperto il file come editor. I file precedenti sono collegabili con i loro link. L'aggiunta del menu e della sincronizzazione ai file con layout precedente va trattata come migrazione separata: il comando di collegamento non ricrea i fogli di una scheda esistente.

## Utilizzo

In **Avanzamento** ogni obiettivo occupa una riga, con una casella per attività nell’ordine della scheda. Spunta le attività in **Attività**. L’intero riepilogo è un link alla scheda. Inserisci i tecnici in **Partecipanti**.

- Modifica i campi condivisi nella riga del Calendario o in **Dati evento**. La riconciliazione usa la copia precedente e la data di modifica per campo. Se due modifiche confliggono e il timestamp manca o coincide, ha precedenza il Calendario.
- In **Documenti**, scegli il modello in **A2**. Spunta **Genera documento** in **C2**. Il trigger periodico del Calendario crea la bozza nella cartella evento, registra il link sotto l’intestazione **Link** e deseleziona la casella. In caso di errore, la nota della casella indica cosa correggere. Lascia **B2** vuota per compilare il modello con i dati disponibili. Per indicazioni aggiuntive, usa una riga per modifica. Esempi: `Ora in: 10:30`, `Sostituisci "un gommone zonale" con "due gommoni zonali"`, `Aggiungi: Portare il certificato medico.`
- Da una scheda, il comando di sincronizzazione attende il trigger del Calendario e mostra l’esito. Riserva D2:E2 nel foglio Dati evento alla richiesta e alla risposta. Dal Calendario il comando opera sulla riga selezionata. Il trigger periodico usa l'account che lo ha installato, con un limite di lavoro per esecuzione.
- **Aggiorna scheda evento e cartella** applica anche rinomina e spostamento. Le modifiche periodiche non spostano cartelle.
- In **Spese**, inserisci un preventivo con numero vuoto. Per un pagamento seleziona una pratica ancora da saldare o **Nuovo pagamento**, compila l'eventuale RIF e spunta **Registra**. Il registro viene elaborato dalla sincronizzazione. Gli errori sono riportati come nota della casella.
- Gli IMP si compilano in `_CONFIG_IMPEGNI` e, quando necessario, direttamente sull'evento o sulla registrazione. Il registro conserva l'IMP usato per il pagamento. Una pratica ha un solo IMP per il residuo; pagamenti e residui sono riepilogati per evento e IMP.
- In **Calendario spese**, compila il **Preventivo inizio anno** sulla riga evento/IMP. Eventi con importi che vengono rimossi dal Calendario restano visibili nel riepilogo come annullati.

## Indicazioni libere con Gemini

Imposta `GEMINI_API_KEY` nelle proprietà dello script del Calendario, come nel progetto Studente–Atleta. Puoi impostare `GEMINI_DOCUMENT_MODEL` se usi un modello diverso. Dopo aver caricato il manifest, autorizza la richiesta esterna con l’account del trigger. Con B2 vuota o con le istruzioni strutturate, la compilazione è locale. Per le istruzioni libere, la Gemini API riceve B2 e il testo della bozza compilata. Gli errori sono riportati nella nota di C2.

## Script da salvare nel Modello Scheda evento 2027

```javascript
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Scheda evento')
    .addItem('Salva e sincronizza', 'sincronizzaScheda')
    .addToUi();
}

function onEdit(e) {
  if (!e || !e.range || e.range.getSheet().getName() !== 'Dati evento') return;
  if (e.range.getColumn() > 2 || e.range.getLastColumn() < 2) return;
  const from = Math.max(4, e.range.getRow());
  const to = Math.min(e.range.getSheet().getLastRow(), e.range.getLastRow());
  if (from <= to) {
    const now = Date.now();
    e.range.getSheet().getRange(from, 3, to - from + 1).setValues(
      Array.from({ length: to - from + 1 }, () => [now]));
  }
}

function sincronizzaScheda() {
  const ui = SpreadsheetApp.getUi();
  let result;
  try {
    const data = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Dati evento');
    if (!data || !data.getRange('B1').getDisplayValue()) {
      throw new Error('[SCHEDA_NON_CONFIGURATA] ID evento mancante.');
    }
    const request = 'SYNC:' + Utilities.getUuid();
    data.getRange('D2').setValue(request);
    SpreadsheetApp.flush();

    const deadline = Date.now() + 325000;
    while (Date.now() < deadline) {
      const [current, response] = data.getRange('D2:E2').getDisplayValues()[0];
      if (current !== request) {
        throw new Error('[RICHIESTA_SOSTITUITA] È stata avviata una nuova richiesta.');
      }
      if (response.startsWith(request + '\n')) {
        result = response.slice(request.length + 1);
        break;
      }
      Utilities.sleep(3000);
    }
    if (!result) {
      throw new Error('[SYNC_TIMEOUT] Il Calendario non ha ancora risposto. La richiesta può essere ancora in attesa.');
    }
  } catch (error) {
    result = 'Errore: ' + (error.message || String(error));
  }
  ui.alert('Salva e sincronizza', result, ui.ButtonSet.OK);
}
```
