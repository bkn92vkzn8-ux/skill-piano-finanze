"""aggiorna_spese.py - scrive le spese reali mensili nel foglio "Piano".

Uso:
    py aggiorna_spese.py [file_excel] [file_json]

Il JSON ha la forma {"2027-01": 812.5, "2027-02": 790}.
Ogni totale va nella colonna H ("Spese reali del mese"), alla riga del mese giusto.

Sicurezza:
- non sovrascrive mai una formula;
- controlla che H5 sia l'intestazione attesa, altrimenti non scrive nulla;
- se il file e' aperto in Excel si ferma;
- prima di salvare crea una copia "_copia_sicurezza".

Esito stampato: "OK: <mesi>", "FILE_APERTO" oppure "ERRORE: ...".
"""
import json
import os
import shutil
import sys

MESI = ["Gen", "Feb", "Mar", "Apr", "Mag", "Giu", "Lug", "Ago", "Set", "Ott", "Nov", "Dic"]
FOGLIO = "Piano"
COL_MESE = "A"
COL_SPESE = "H"
INTESTAZIONE = "Spese reali del mese"


def main():
    file_xlsx = sys.argv[1] if len(sys.argv) > 1 else "modello_piano_rientro.xlsx"
    file_json = sys.argv[2] if len(sys.argv) > 2 else "spese.json"
    try:
        from openpyxl import load_workbook
    except ImportError:
        print("ERRORE: manca openpyxl. Scrivi: py -m pip install openpyxl")
        return 1
    if not os.path.exists(file_xlsx):
        print("ERRORE: non trovo " + file_xlsx)
        return 1
    cartella, nome = os.path.split(os.path.abspath(file_xlsx))
    if os.path.exists(os.path.join(cartella, "~$" + nome)):
        print("FILE_APERTO")
        return 2
    try:
        with open(file_json, encoding="utf-8") as f:
            totali = json.load(f)
    except FileNotFoundError:
        print("ERRORE: non trovo " + file_json)
        return 1
    except ValueError:
        print("ERRORE: " + file_json + " non e' un JSON valido")
        return 1

    wb = load_workbook(file_xlsx)
    if FOGLIO not in wb.sheetnames:
        print("ERRORE: nel file manca il foglio " + FOGLIO)
        return 1
    ws = wb[FOGLIO]
    if not str(ws[COL_SPESE + "5"].value or "").startswith(INTESTAZIONE):
        print("ERRORE: la colonna " + COL_SPESE + " non e' '" + INTESTAZIONE + "': non scrivo nulla")
        return 1

    righe = {}
    for r in range(6, ws.max_row + 1):
        parti = str(ws[COL_MESE + str(r)].value or "").split()
        if len(parti) == 2 and parti[0] in MESI and parti[1].isdigit():
            righe["%s-%02d" % (parti[1], MESI.index(parti[0]) + 1)] = r

    scritti = []
    for mese in sorted(totali):
        r = righe.get(mese)
        if r is None:
            continue
        cella = ws[COL_SPESE + str(r)]
        if isinstance(cella.value, str) and cella.value.startswith("="):
            continue
        try:
            nuovo = round(float(totali[mese]), 2)
        except (TypeError, ValueError):
            print("ERRORE: valore non numerico per " + mese)
            return 1
        if cella.value != nuovo:
            cella.value = nuovo
            scritti.append(mese)

    if scritti:
        shutil.copy2(file_xlsx, file_xlsx.replace(".xlsx", "_copia_sicurezza.xlsx"))
        try:
            wb.save(file_xlsx)
        except PermissionError:
            print("FILE_APERTO")
            return 2
    print("OK: " + (", ".join(scritti) if scritti else "nessuno"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
