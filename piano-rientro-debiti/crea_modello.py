"""crea_modello.py - crea un modello Excel di esempio per un piano di rientro debiti.

Uso:
    py crea_modello.py [anno] [mese] [file_output]

Esempio:
    py crea_modello.py 2027 1 modello_piano_rientro.xlsx

I valori in blu del foglio "Impostazioni" sono di esempio: sostituiscili con i tuoi.
Il foglio "Piano" ha una riga per mese (24 mesi) e usa solo formule.
"""
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

MESI = ["Gen", "Feb", "Mar", "Apr", "Mag", "Giu", "Lug", "Ago", "Set", "Ott", "Nov", "Dic"]
N_MESI = 24
PRIMA_RIGA = 6
BLU = Font(color="0000FF")
GRASSETTO = Font(bold=True)
INTESTAZIONE = PatternFill("solid", fgColor="DDEBF7")

IMPOSTAZIONI = [
    ("Entrata mensile netta", 1500),
    ("Spese fisse mensili (affitto, bollette, ...)", 700),
    ("Spese variabili previste al mese", 300),
    ("Debito iniziale", 5000),
    ("Rata mensile del debito", 300),
]


def etichette_mesi(anno, mese):
    out = []
    for i in range(N_MESI):
        m = (mese - 1 + i) % 12
        a = anno + (mese - 1 + i) // 12
        out.append("%s %d" % (MESI[m], a))
    return out


def crea(anno, mese, percorso):
    wb = Workbook()
    imp = wb.active
    imp.title = "Impostazioni"
    imp["A1"] = "Impostazioni (i valori in blu si modificano)"
    imp["A1"].font = GRASSETTO
    for i, (nome, valore) in enumerate(IMPOSTAZIONI):
        r = 4 + i
        imp["A%d" % r] = nome
        imp["B%d" % r] = valore
        imp["B%d" % r].font = BLU
    imp.column_dimensions["A"].width = 46
    imp.column_dimensions["B"].width = 14

    pia = wb.create_sheet("Piano")
    pia["A1"] = "Piano di rientro debiti"
    pia["A1"].font = GRASSETTO
    pia["A3"] = "Le colonne con le formule non si toccano. Compila solo 'Spese reali del mese' a mese chiuso."
    intest = ["Mese", "Entrata", "Spese fisse", "Spese variabili previste", "Rata debito",
              "Avanzo previsto", "Debito residuo", "Spese reali del mese", "Avanzo reale"]
    for c, t in enumerate(intest, start=1):
        cella = pia.cell(row=5, column=c, value=t)
        cella.font = GRASSETTO
        cella.fill = INTESTAZIONE
        cella.alignment = Alignment(wrap_text=True, vertical="center")
        pia.column_dimensions[cella.column_letter].width = 16
    for i, etichetta in enumerate(etichette_mesi(anno, mese)):
        r = PRIMA_RIGA + i
        prec = "Impostazioni!$B$7" if i == 0 else "G%d" % (r - 1)
        pia["A%d" % r] = etichetta
        pia["B%d" % r] = "=Impostazioni!$B$4"
        pia["C%d" % r] = "=Impostazioni!$B$5"
        pia["D%d" % r] = "=Impostazioni!$B$6"
        pia["E%d" % r] = "=MIN(Impostazioni!$B$8,%s)" % prec
        pia["F%d" % r] = "=B%d-C%d-D%d-E%d" % (r, r, r, r)
        pia["G%d" % r] = "=%s-E%d" % (prec, r)
        pia["H%d" % r].font = BLU
        pia["I%d" % r] = '=IF(H%d="","",B%d-C%d-H%d-E%d)' % (r, r, r, r, r)
        for col in "BCDEFGHI":
            pia["%s%d" % (col, r)].number_format = '#,##0.00'
    pia.freeze_panes = "B6"
    wb.save(percorso)


if __name__ == "__main__":
    a = int(sys.argv[1]) if len(sys.argv) > 1 else 2027
    m = int(sys.argv[2]) if len(sys.argv) > 2 else 1
    f = sys.argv[3] if len(sys.argv) > 3 else "modello_piano_rientro.xlsx"
    if not 1 <= m <= 12:
        sys.exit("ERRORE: il mese deve essere tra 1 e 12")
    crea(a, m, f)
    print("OK: creato " + f)
