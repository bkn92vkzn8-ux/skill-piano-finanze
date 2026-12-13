# Skill per Claude: piano finanze

Questo repository contiene due skill per Claude. Nessuna contiene dati personali, importi o file Excel reali.

| Skill | A cosa serve |
|---|---|
| `piano-rientro-debiti/` | Versione generica: crea un modello Excel di esempio e registra le spese reali mese per mese. |
| `piano-finanze/` | Versione legata a una struttura Excel specifica (fogli `Impostazioni` e `Piano`, file JSON dell'app). Serve come esempio. |

## Installazione

Copia la cartella della skill in:

- `~/.claude/skills/` per averla in tutti i progetti, oppure
- `.claude/skills/` dentro il progetto per usarla solo lì.

Per la versione generica serve Python con `openpyxl` (`py -m pip install openpyxl`).

## Avvertenza

Le skill fanno solo conti e organizzazione. Non sono consulenza finanziaria o di investimento.

## Licenza

MIT, vedi il file `LICENSE`.
