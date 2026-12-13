---
name: piano-rientro-debiti
description: Crea e tiene aggiornato in Excel un piano di rientro dei debiti con le spese reali mese per mese. Usala quando l'utente vuole un piano di rientro, un modello Excel per debiti e spese, o registrare le spese reali del mese.
---

# Piano di rientro debiti in Excel

Aiuta a creare un piano di rientro dei debiti in Excel e a registrare le spese reali di ogni mese.

## File della skill

| File | Ruolo |
|---|---|
| `crea_modello.py` | Crea un modello Excel di esempio (`Impostazioni` + `Piano`, 24 mesi). |
| `aggiorna_spese.py` | Scrive in Excel i totali delle spese reali mensili. |

## Modello Excel

- **Impostazioni**: i valori in blu sono gli input (entrata, spese fisse, spese variabili, debito iniziale, rata).
- **Piano**: una riga per mese, solo formule, tranne la colonna `H` "Spese reali del mese" (input a mese chiuso).
  Calcola avanzo previsto, debito residuo e avanzo reale.

## Flussi di lavoro

### Creare il modello
1. Chiedi all'utente da quale mese partire, poi esegui `py crea_modello.py ANNO MESE file.xlsx`.
2. Spiega le celle in blu e fai inserire i suoi valori **solo dopo che li ha scelti lui**.

### Registrare le spese reali
1. Raccogli i totali in un JSON `{"2027-01": 812.5}` (chiavi `AAAA-MM`).
2. Mostra cosa verrà scritto e aspetta un sì chiaro.
3. Esegui `py aggiorna_spese.py file.xlsx spese.json` e riporta l'esito: `OK: <mesi>`, `FILE_APERTO` o `ERRORE: ...`.
4. Se manca `openpyxl`: `py -m pip install openpyxl`.

## Regole di sicurezza

- Non sovrascrivere mai formule.
- Se esiste `~$nomefile.xlsx` il file è aperto in Excel: fermati e chiedi di chiuderlo.
- Lo script fa una copia di sicurezza prima di salvare.
- Controlla le intestazioni prima di scrivere; se non coincidono, non scrivere nulla.

## Limiti

- Fai solo conti e organizzazione del piano. Non dare consulenza di investimento né consigli finanziari personalizzati: per quelli serve un consulente abilitato.
- I dati finanziari dell'utente sono privati: non metterli in repository pubblici.
