# Skill per Claude: piano finanze

Questo repository contiene due skill per Claude e un'app web di esempio. Nessuna contiene dati personali, importi o file Excel reali.

| Skill | A cosa serve |
|---|---|
| `piano-rientro-debiti/` | Versione generica: crea un modello Excel di esempio e registra le spese reali mese per mese. |
| `app-piano-e-spese/` | App web (un solo file HTML) con spese del mese, piano di rientro dei debiti e impostazioni. Grafica da app di budget per telefono. Gli importi sono numeri di esempio da cambiare in Impostazioni. |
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
