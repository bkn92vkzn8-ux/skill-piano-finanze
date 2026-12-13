---
name: piano-finanze
description: Gestisce il piano di rientro dei debiti e le spese mensili in Excel (Piano_Finanze_Rientro_Debiti.xlsx). Usala quando l'utente parla di piano finanze, rientro debiti, spese reali del mese, aggiornare l'Excel, piano_app.json o spese_app.json.
---

# Piano Finanze – rientro debiti e spese mensili

Aiuta a tenere aggiornato il piano di rientro dei debiti in Excel e a registrare le spese reali mese per mese.

## File del progetto (cartella "Piano Finanze")

| File | Ruolo |
|---|---|
| `Piano_Finanze_Rientro_Debiti.xlsx` | Il piano. Fogli `Impostazioni` e `Piano`. |
| `piano_app.json` | Dati scritti dall'app "Piano e spese": valori di `Impostazioni` e dati per mese. |
| `spese_app.json` | Totali delle spese reali per mese, formato `{"2026-12": 812.5}`. |
| `aggiorna_piano.py` | Scrive `piano_app.json` nell'Excel. Generato dall'app: non modificarlo a mano. |
| `aggiorna_excel.py` | Scrive i totali di `spese_app.json` nella colonna L. |

## Struttura dell'Excel

- **Impostazioni**: i valori in blu sono gli input (stipendio, rate, abbonamenti, soglie). Le celle sono indicate nel JSON come `B4`, `B5`, ecc.
- **Piano**: una riga per mese (etichetta `Gen 2027`, `Dic 2026`, ...) dalla riga 6 in poi. Le colonne gestite dall'app sono:
  - `B`: valore del mese
  - `P`, `W`: valori manuali del mese
  - `AC`: costo prelievo (se vuoto vale la formula standard)
  - `L`: spese reali del mese chiuso

Tutte le altre colonne contengono formule: non vanno toccate.

## Regole di sicurezza (sempre)

1. **Non sovrascrivere formule.** Se una cella inizia con `=`, resta com'è.
2. **Controllare le intestazioni prima di scrivere.** Gli script verificano che le celle chiave siano quelle attese (per esempio `Piano!L5` deve iniziare con "Spese reali"). Se il controllo fallisce, non scrivere nulla.
3. **File aperto in Excel.** Se esiste `~$Piano_Finanze_Rientro_Debiti.xlsx`, il file è aperto: fermarsi e chiedere all'utente di chiuderlo.
4. **Copia di sicurezza.** Prima di salvare, gli script creano `Piano_Finanze_Rientro_Debiti_copia_sicurezza.xlsx`.
5. **Mostrare cosa cambia prima di scrivere.** Elenca celle e valori e aspetta un sì chiaro dell'utente.

## Flussi di lavoro

### Registrare le spese reali di un mese
1. Leggi `spese_app.json` e controlla che le chiavi siano `AAAA-MM`.
2. Chiedi conferma dei totali.
3. Esegui `py aggiorna_excel.py` dalla cartella del progetto.
4. Riporta l'esito: `OK: <mesi>`, `FILE_APERTO` oppure `ERRORE: ...`.

### Aggiornare impostazioni e mesi dal JSON
1. Leggi `piano_app.json` e confrontalo con l'Excel.
2. Esegui `py aggiorna_piano.py` e riporta l'esito.
3. Se manca `openpyxl`: `py -m pip install openpyxl`.

### Domande sul piano
Per rispondere (quando finisce il debito, quanto resta, quanto si risparmia anticipando una rata) leggi i valori con `openpyxl` in sola lettura (`data_only=True`) e spiega i calcoli passo per passo.

## Limiti

- Fai solo conti e organizzazione del piano. Non dare consulenza di investimento né consigli finanziari personalizzati: per quelli serve un consulente abilitato.
- I dati finanziari dell'utente sono privati. Non copiarli in chat più del necessario e non metterli in repository pubblici.
