"""
creditfile_analyse.py
---------------------
Leest creditfile.xlsx en schrijft:
  creditfile_rapport.pdf  — één PDF met voorblad, datasamenvatting en toelichting

Gebruik:
    python creditfile_analyse.py [pad_naar_creditfile.xlsx]

Als geen pad wordt opgegeven wordt 'creditfile.xlsx' in de huidige map gebruikt.

Vereisten:
    pip install pandas openpyxl reportlab
"""

import sys
import pandas as pd
from pathlib import Path
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, HRFlowable
from reportlab.lib import colors


# ---------------------------------------------------------------------------
# Hulpfuncties
# ---------------------------------------------------------------------------

def fmt(val, bedrag=False):
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    s = str(val).strip()
    if s.endswith(" 00:00:00"):
        s = s[:-9]
    if bedrag:
        try:
            return f"EUR {float(val):,.2f}"
        except (TypeError, ValueError):
            pass
    return s


def ok(val):
    try:
        return not pd.isna(val)
    except (TypeError, ValueError):
        return True


# ---------------------------------------------------------------------------
# Inlezen
# ---------------------------------------------------------------------------

def lees_bestand(pad):
    return pd.read_excel(pad, sheet_name=None, header=0)


# ---------------------------------------------------------------------------
# Tabblad: General
# ---------------------------------------------------------------------------

def verwerk_general(sheets):
    df = sheets.get("General")
    if df is None:
        return [], []

    persoons_kolommen = [
        "Voor- en achternaam", "Klantnummer", "Geboortedatum",
        "Persoon geidentificeerd", "Adres", "E-mail", "Mobiel nummer",
        "Woonland", "Land van herkomst", "Staatsburgerschap", "B-Secure",
    ]

    personen = []
    for _, row in df.iterrows():
        naam = fmt(row.get("Voor- en achternaam", ""))
        klantnr = fmt(row.get("Klantnummer", ""))
        if not naam and not klantnr:
            continue
        persoon = {}
        for k in persoons_kolommen:
            if k in df.columns:
                v = fmt(row[k])
                if v:
                    persoon[k] = v
        if persoon:
            personen.append(persoon)

    toest_records = []
    toest_col, datum_col, geldig_col = "Soort toestemming", "Datum.3", "Geldig tot.3"
    if toest_col in df.columns:
        for _, row in df.iterrows():
            soort = fmt(row.get(toest_col, ""))
            if not soort:
                continue
            record = {"Soort toestemming": soort}
            if datum_col in df.columns:
                d = fmt(row[datum_col])
                if d:
                    record["Datum"] = d
            if geldig_col in df.columns:
                g = fmt(row[geldig_col])
                if g:
                    record["Geldig tot"] = g
            toest_records.append(record)

    return personen, toest_records


# ---------------------------------------------------------------------------
# Tabblad: Loan Applications and contracts
# ---------------------------------------------------------------------------

LOAN_KERNVELDEN = [
    "Leningaanvraag nummer", "LeningaanvraagID",
    "Startdatum leningaanvraag",
    "Datum van ondertekening van de leningsovereenkomst",
    "Besluit tot uitlening", "Reden voor een negatief leenbesluit",
    "Aangevraagd leenbedrag", "Bedrag van het gesloten contract",
    "Contractkosten", "Contractperiode in maanden",
    "Rentepercentage van het afgesloten contract",
    "Jaarlijks kosten percentage (JKP) van het gesloten contract",
    "Contractstatus",
    "Inkomsten gedeclareerd op aanvraag",
    "Totaal bij aanvraag gedeclareerde passiva",
    "Op aanvraag gedeclareerde verblijfskosten",
    "Inkomsten gebruikt in solvabiliteitsanalyse",
    "Verplichtingen berekend in de solvabiliteitsanalyse met vrije kasbuffer (met uitzondering van Bondora en herfinancierbaar)",
    "Kosten van levensonderhoud gebruikt in solvabiliteitsanalyse",
    "Gratis geld", "Bondora risicoscore",
    "Datum van de aanvraag van kredietinformatie",
    "Resultaten van het onderzoek naar kredietinformatie",
    "Kredietregister aanvraag gedaan", "Uitgaven aan kansspelen",
    "Bondora's interne controle van het betalingsgedrag is geslaagd",
    "Gebruikt rekeningoverzicht (FileID)",
]

BEDRAG_VELDEN = {
    "Inkomsten gedeclareerd op aanvraag",
    "Totaal bij aanvraag gedeclareerde passiva",
    "Op aanvraag gedeclareerde verblijfskosten",
    "Inkomsten gebruikt in solvabiliteitsanalyse",
    "Verplichtingen berekend in de solvabiliteitsanalyse met vrije kasbuffer (met uitzondering van Bondora en herfinancierbaar)",
    "Kosten van levensonderhoud gebruikt in solvabiliteitsanalyse",
    "Gratis geld", "Aangevraagd leenbedrag",
    "Bedrag van het gesloten contract", "Contractkosten",
    "Uitgaven aan kansspelen",
}


def verwerk_loans(sheets):
    df = sheets.get("Loan Applications and contracts")
    return df if df is not None else pd.DataFrame()


# ---------------------------------------------------------------------------
# Tabblad: Scoring
# ---------------------------------------------------------------------------

def verwerk_scoring(sheets):
    df = sheets.get("Scoring")
    return df if df is not None else pd.DataFrame()


# ---------------------------------------------------------------------------
# Tabblad: Bank Statement
# ---------------------------------------------------------------------------

def verwerk_bankstatement(sheets):
    df = sheets.get("Bank Statement")
    if df is None:
        return pd.DataFrame(), {}

    datum_col = next(
        (c for c in df.columns if "datum" in c.lower() or "date" in c.lower()), None)
    som_col = next(
        (c for c in df.columns if c.lower() == "som" or "amount" in c.lower()), None)

    stats = {"rijen": len(df), "kolommen": list(df.columns)}

    if datum_col:
        datums = pd.to_datetime(df[datum_col], errors="coerce").dropna()
        if not datums.empty:
            stats["periode_van"] = datums.min().strftime("%d-%m-%Y")
            stats["periode_tot"] = datums.max().strftime("%d-%m-%Y")

    if som_col:
        bedragen = pd.to_numeric(df[som_col], errors="coerce").dropna()
        stats["totaal_inkomend"] = round(float(bedragen[bedragen > 0].sum()), 2)
        stats["totaal_uitgaand"] = round(float(bedragen[bedragen < 0].sum()), 2)
        stats["netto"] = round(float(bedragen.sum()), 2)

    return df, stats


# ---------------------------------------------------------------------------
# Tabblad: Bank Statement details
# ---------------------------------------------------------------------------

def verwerk_bankdetails(sheets):
    df = sheets.get("Bank Statement details")
    if df is None:
        return pd.DataFrame(), {}

    stats = {"rijen": len(df), "kolommen": list(df.columns)}

    cat_col = next(
        (c for c in df.columns if "soort" in c.lower() or "type" in c.lower()), None)
    if cat_col:
        stats["categorieen"] = df[cat_col].value_counts().to_dict()

    som_col = next(
        (c for c in df.columns if c.lower() == "som" or "amount" in c.lower()), None)
    if som_col:
        bedragen = pd.to_numeric(df[som_col], errors="coerce").dropna()
        stats["totaal_inkomend"] = round(float(bedragen[bedragen > 0].sum()), 2)
        stats["totaal_uitgaand"] = round(float(bedragen[bedragen < 0].sum()), 2)

    return df, stats


# ---------------------------------------------------------------------------
# PDF stijlen
# ---------------------------------------------------------------------------

def maak_stijlen():
    return {
        "titel_voor": ParagraphStyle("TV", fontSize=24, leading=30,
            alignment=TA_CENTER, fontName="Helvetica-Bold",
            textColor=colors.HexColor("#1a1a1a"), spaceAfter=16),
        "sub_voor": ParagraphStyle("SV", fontSize=13, leading=18,
            alignment=TA_CENTER, fontName="Helvetica",
            textColor=colors.HexColor("#444444"), spaceAfter=6),
        "h1": ParagraphStyle("H1", fontSize=13, leading=17,
            fontName="Helvetica-Bold", textColor=colors.HexColor("#1a1a1a"),
            spaceBefore=16, spaceAfter=5),
        "h2": ParagraphStyle("H2", fontSize=11, leading=15,
            fontName="Helvetica-Bold", textColor=colors.HexColor("#333333"),
            spaceBefore=10, spaceAfter=3),
        "body": ParagraphStyle("Body", fontSize=10, leading=14,
            fontName="Helvetica", textColor=colors.HexColor("#1a1a1a"),
            spaceAfter=4, alignment=TA_JUSTIFY),
        "mono": ParagraphStyle("Mono", fontSize=8.5, leading=12,
            fontName="Courier", textColor=colors.HexColor("#222222"),
            spaceAfter=1, leftIndent=10),
    }


def lijn(story):
    story.append(HRFlowable(width="100%", thickness=0.5,
        color=colors.HexColor("#cccccc"), spaceAfter=6, spaceBefore=2))


# ---------------------------------------------------------------------------
# PDF opbouwen
# ---------------------------------------------------------------------------

def genereer_pdf(uitvoerpad, bestandsnaam, personen, toestemmingen,
                 loans_df, scoring_df, bs_stats, bsd_stats, dossiernummer=""):

    s = maak_stijlen()
    story = []

    naam = personen[0].get("Voor- en achternaam", "") if personen else ""
    klantnr = personen[0].get("Klantnummer", "") if personen else ""

    # ------------------------------------------------------------------
    # VOORBLAD
    # ------------------------------------------------------------------
    story.append(Spacer(1, 5 * cm))
    story.append(Paragraph("Kredietbeoordelingsinformatie middels creditfile", s["titel_voor"]))
    story.append(Spacer(1, 0.4 * cm))
    story.append(HRFlowable(width="60%", thickness=1.5,
        color=colors.HexColor("#333333"), hAlign="CENTER", spaceAfter=16))
    story.append(Spacer(1, 0.4 * cm))
    story.append(Paragraph("DATASAMENVATTING", s["sub_voor"]))
    story.append(Paragraph("&amp;", s["sub_voor"]))
    story.append(Paragraph("TOELICHTING", s["sub_voor"]))
    story.append(Spacer(1, 1.2 * cm))
    if dossiernummer:
        story.append(Paragraph(f"Dossiernummer {dossiernummer}", s["sub_voor"]))
    if naam:
        story.append(Paragraph(naam, s["sub_voor"]))
    if klantnr:
        story.append(Paragraph(f"Klantnummer {klantnr}", s["sub_voor"]))
    story.append(PageBreak())

    # ------------------------------------------------------------------
    # DEEL 1: DATASAMENVATTING
    # ------------------------------------------------------------------
    story.append(Paragraph("DATASAMENVATTING", s["titel_voor"]))
    story.append(Paragraph(f"Bestand: {bestandsnaam}", s["body"]))
    lijn(story)

    # 1. Persoonsgegevens
    story.append(Paragraph("1. Persoonsgegevens", s["h1"]))
    lijn(story)
    for i, persoon in enumerate(personen):
        if len(personen) > 1:
            story.append(Paragraph(f"Persoon {i + 1}", s["h2"]))
        for k, v in persoon.items():
            story.append(Paragraph(f"{k}: {v}", s["mono"]))

    if toestemmingen:
        story.append(Paragraph("Toestemmingsrecords", s["h2"]))
        story.append(Paragraph(f"Aantal: {len(toestemmingen)}", s["body"]))
        for rec in toestemmingen:
            soort = rec.get("Soort toestemming", "")
            datum = rec.get("Datum", "")
            geldig = rec.get("Geldig tot", "")
            r = soort
            if datum:
                r += f" — verleend: {datum}"
            if geldig:
                r += f" — geldig tot: {geldig}"
            story.append(Paragraph(r, s["mono"]))

    # 2. Leningaanvragen
    story.append(Paragraph("2. Leningaanvragen en contracten", s["h1"]))
    lijn(story)
    if not loans_df.empty:
        story.append(Paragraph(
            f"Aanvragen: {len(loans_df)}  |  Kolommen: {len(loans_df.columns)}", s["body"]))
        story.append(Paragraph("Kerngegevens", s["h2"]))
        for idx, row in loans_df.iterrows():
            aanvraagnr = fmt(row.get("Leningaanvraag nummer", f"#{idx+1}"))
            story.append(Paragraph(f"Aanvraag {aanvraagnr}", s["h2"]))
            for veld in LOAN_KERNVELDEN:
                if veld not in loans_df.columns:
                    continue
                raw = row[veld]
                if not ok(raw):
                    continue
                story.append(Paragraph(
                    f"{veld}: {fmt(raw, bedrag=(veld in BEDRAG_VELDEN))}", s["mono"]))

        story.append(Paragraph("Alle velden", s["h2"]))
        for idx, row in loans_df.iterrows():
            aanvraagnr = fmt(row.get("Leningaanvraag nummer", f"#{idx+1}"))
            story.append(Paragraph(f"Aanvraag {aanvraagnr}:", s["body"]))
            for col in loans_df.columns:
                raw = row[col]
                if not ok(raw):
                    continue
                story.append(Paragraph(
                    f"{col}: {fmt(raw, bedrag=(col in BEDRAG_VELDEN))}", s["mono"]))
    else:
        story.append(Paragraph("Geen aanvraaggegevens gevonden.", s["body"]))

    # 3. Scoring
    story.append(Paragraph("3. Risicoscoring", s["h1"]))
    lijn(story)
    if not scoring_df.empty:
        story.append(Paragraph(f"Scorerecords: {len(scoring_df)}", s["body"]))
        for idx, row in scoring_df.iterrows():
            aanvraagnr = fmt(row.get("Nummer van de leningaanvraag", f"#{idx+1}"))
            story.append(Paragraph(f"Aanvraag {aanvraagnr}", s["h2"]))
            for col in scoring_df.columns:
                val = fmt(row[col])
                if val and val != "nan":
                    story.append(Paragraph(f"{col}: {val}", s["mono"]))
    else:
        story.append(Paragraph("Geen scoringdata gevonden.", s["body"]))

    # 4. Bankafschriften
    story.append(Paragraph("4. Bankafschriften", s["h1"]))
    lijn(story)
    if bs_stats:
        story.append(Paragraph(f"Transactieregels: {bs_stats.get('rijen', '?')}", s["body"]))
        if "periode_van" in bs_stats:
            story.append(Paragraph(
                f"Periode: {bs_stats['periode_van']} t/m {bs_stats['periode_tot']}", s["body"]))
        if "totaal_inkomend" in bs_stats:
            story.append(Paragraph(
                f"Totaal inkomend: EUR {bs_stats['totaal_inkomend']:,.2f}", s["body"]))
            story.append(Paragraph(
                f"Totaal uitgaand: EUR {bs_stats['totaal_uitgaand']:,.2f}", s["body"]))
            story.append(Paragraph(
                f"Netto: EUR {bs_stats['netto']:,.2f}", s["body"]))
    else:
        story.append(Paragraph("Geen bankafschriftgegevens gevonden.", s["body"]))

    # 5. Gecategoriseerde transacties
    story.append(Paragraph("5. Gecategoriseerde transacties", s["h1"]))
    lijn(story)
    if bsd_stats:
        story.append(Paragraph(f"Regels: {bsd_stats.get('rijen', '?')}", s["body"]))
        if "totaal_inkomend" in bsd_stats:
            story.append(Paragraph(
                f"Inkomend: EUR {bsd_stats['totaal_inkomend']:,.2f}  |  "
                f"Uitgaand: EUR {bsd_stats['totaal_uitgaand']:,.2f}", s["body"]))
        if "categorieen" in bsd_stats:
            story.append(Paragraph("Transactietypes:", s["h2"]))
            for cat, aantal in sorted(bsd_stats["categorieen"].items(),
                                      key=lambda x: x[1], reverse=True):
                story.append(Paragraph(f"{cat}: {aantal}", s["mono"]))
    else:
        story.append(Paragraph("Geen transactiegegevens gevonden.", s["body"]))

    # ------------------------------------------------------------------
    # LEGE PAGINA
    # ------------------------------------------------------------------
    story.append(PageBreak())
    story.append(Paragraph("", s["body"]))
    story.append(PageBreak())

    # ------------------------------------------------------------------
    # DEEL 2: TOELICHTING
    # ------------------------------------------------------------------
    story.append(Paragraph("TOELICHTING KREDIETWAARDIGHEIDSTOETS", s["titel_voor"]))
    story.append(Paragraph(f"Op basis van: {bestandsnaam}", s["body"]))
    lijn(story)

    # 1. Inleiding
    story.append(Paragraph("1. Inleiding en wettelijk kader", s["h1"]))
    lijn(story)
    story.append(Paragraph(
        "Op grond van artikel 4:34 Wft is een kredietverstrekker verplicht om, voorafgaand aan het "
        "sluiten van een kredietovereenkomst, de kredietwaardigheid van de consument te beoordelen. "
        "Deze verplichting vloeit tevens voort uit artikel 8 van Richtlijn 2008/48/EG. De toets dient "
        "te worden uitgevoerd aan de hand van inkomens- en lastengegevens die door de aanvrager zijn "
        "verstrekt, aangevuld met raadpleging van externe registers zoals het Bureau Krediet "
        "Registratie (BKR).", s["body"]))
    story.append(Paragraph(
        "Het onderhavige creditfile-bestand bevat de geregistreerde gegevens waarop de "
        "kredietverstrekker haar kredietbeoordeling heeft gebaseerd. Hieronder wordt per component "
        "van de beoordeling toegelicht welke gegevens zijn verzameld en hoe deze hebben bijgedragen "
        "aan het besluit tot al dan niet verstrekken van krediet.", s["body"]))

    # 2. Debiteur
    story.append(Paragraph("2. Gegevens debiteur", s["h1"]))
    lijn(story)
    if personen:
        for k, v in personen[0].items():
            story.append(Paragraph(f"<b>{k}:</b> {v}", s["body"]))
        if len(personen) > 1:
            story.append(Spacer(1, 0.3 * cm))
            story.append(Paragraph(
                "Het bestand bevat tevens een tweede klantprofiel:", s["body"]))
            for k, v in personen[1].items():
                story.append(Paragraph(f"<b>{k}:</b> {v}", s["body"]))

    # 3. Inkomen en lasten
    story.append(Paragraph("3. Inkomen en lasten", s["h1"]))
    lijn(story)
    story.append(Paragraph(
        "Uit het tabblad 'Loan Applications and contracts' blijkt dat per aanvraag de volgende "
        "financiële gegevens zijn geregistreerd en gebruikt in de solvabiliteitsanalyse:", s["body"]))
    if not loans_df.empty:
        veldmap = [
            ("Gedeclareerd inkomen (aanvraag)",
             "Inkomsten gedeclareerd op aanvraag", True),
            ("Inkomen gebruikt in solvabiliteitsanalyse",
             "Inkomsten gebruikt in solvabiliteitsanalyse", True),
            ("Gedeclareerde passiva (aanvraag)",
             "Totaal bij aanvraag gedeclareerde passiva", True),
            ("Verplichtingen in solvabiliteitsanalyse",
             "Verplichtingen berekend in de solvabiliteitsanalyse met vrije kasbuffer "
             "(met uitzondering van Bondora en herfinancierbaar)", True),
            ("Gedeclareerde verblijfskosten",
             "Op aanvraag gedeclareerde verblijfskosten", True),
            ("Kosten van levensonderhoud",
             "Kosten van levensonderhoud gebruikt in solvabiliteitsanalyse", True),
            ("Vrij beschikbaar geld na toets", "Gratis geld", True),
        ]
        for idx, row in loans_df.iterrows():
            aanvraagnr = fmt(row.get("Leningaanvraag nummer", f"#{idx+1}"))
            story.append(Paragraph(f"<b>Aanvraag {aanvraagnr}</b>", s["body"]))
            for label, col, bedrag in veldmap:
                if col in loans_df.columns:
                    raw = row[col]
                    if ok(raw):
                        story.append(Paragraph(
                            f"{label}: {fmt(raw, bedrag=bedrag)}", s["mono"]))

    # 4. Risicoscore
    story.append(Paragraph("4. Risicoscore en beslissingsproces", s["h1"]))
    lijn(story)
    story.append(Paragraph(
        "Het tabblad Scoring bevat de risicoscoreberekening per aanvraag. De score is het resultaat "
        "van een geautomatiseerd model dat inkomens-, lasten- en krediethistoriegegevens combineert "
        "tot een enkelvoudige risico-indicator (NPD en ANPD12). Op basis van deze score bepaalt de "
        "kredietverstrekker of krediet wordt verstrekt en tegen welke condities.", s["body"]))
    if not scoring_df.empty:
        for idx, row in scoring_df.iterrows():
            aanvraagnr = fmt(row.get("Nummer van de leningaanvraag", f"#{idx+1}"))
            datum = fmt(row.get("Datum berekening van score", ""))
            resultaat = fmt(row.get("Resultaat score", ""))
            story.append(Paragraph(
                f"<b>Aanvraag {aanvraagnr}</b> (berekend: {datum})", s["body"]))
            story.append(Paragraph(f"Resultaat: {resultaat}", s["mono"]))

    # 5. Contractgegevens
    story.append(Paragraph("5. Contractgegevens", s["h1"]))
    lijn(story)
    if not loans_df.empty:
        for idx, row in loans_df.iterrows():
            aanvraagnr = fmt(row.get("Leningaanvraag nummer", f"#{idx+1}"))
            story.append(Paragraph(f"<b>Aanvraag {aanvraagnr}</b>", s["body"]))
            for label, col, bedrag in [
                ("Besluit", "Besluit tot uitlening", False),
                ("Contractbedrag", "Bedrag van het gesloten contract", True),
                ("Contractkosten", "Contractkosten", True),
                ("Looptijd (maanden)", "Contractperiode in maanden", False),
                ("Rentepercentage", "Rentepercentage van het afgesloten contract", False),
                ("JKP", "Jaarlijks kosten percentage (JKP) van het gesloten contract", False),
                ("Contractstatus", "Contractstatus", False),
                ("Datum ondertekening",
                 "Datum van ondertekening van de leningsovereenkomst", False),
            ]:
                if col in loans_df.columns:
                    raw = row[col]
                    if ok(raw):
                        story.append(Paragraph(
                            f"{label}: {fmt(raw, bedrag=bedrag)}", s["mono"]))

    # 6. Conclusie
    story.append(Paragraph("6. Conclusie", s["h1"]))
    lijn(story)
    story.append(Paragraph(
        "Op grond van het voorgaande kan worden geconcludeerd dat de kredietverstrekker de in "
        "artikel 4:34 Wft voorgeschreven kredietwaardigheidstoets heeft uitgevoerd. Het "
        "creditfile-bestand biedt inzicht in de verzamelde gegevens, de gehanteerde methodiek en "
        "het resulterende besluit. Voor zover de rechtbank nadere verduidelijking wenst over de "
        "specifieke berekening of de BKR-raadpleging, kan de kredietverstrekker nadere technische "
        "documentatie en logbestanden overleggen.", s["body"]))

    # ------------------------------------------------------------------
    # Genereer PDF
    # ------------------------------------------------------------------
    doc = SimpleDocTemplate(
        str(uitvoerpad),
        pagesize=A4,
        leftMargin=2.5 * cm, rightMargin=2.5 * cm,
        topMargin=2.5 * cm, bottomMargin=2.5 * cm,
        title="Kredietbeoordelingsinformatie middels creditfile",
    )
    doc.build(story)
    print(f"  -> {uitvoerpad}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def verwerk_bestand(invoerpad):
    """Verwerkt één creditfile en schrijft de PDF naar dezelfde map."""
    bestandsnaam = invoerpad.name

    # Dossiernummer uit bestandsnaam halen: creditfile_<dossiernummer>.xlsx
    stam = invoerpad.stem  # bijv. "creditfile_12345"
    if "_" in stam:
        dossiernummer = stam.split("_", 1)[1]
    else:
        dossiernummer = ""

    print(f"\nInlezen: {invoerpad} (dossiernummer: {dossiernummer or 'onbekend'})")
    sheets = lees_bestand(invoerpad)
    print(f"  Tabbladen: {list(sheets.keys())}")

    personen, toestemmingen = verwerk_general(sheets)
    loans_df = verwerk_loans(sheets)
    scoring_df = verwerk_scoring(sheets)
    _bs_df, bs_stats = verwerk_bankstatement(sheets)
    _bsd_df, bsd_stats = verwerk_bankdetails(sheets)

    pdf_naam = f"creditfile_rapport_{dossiernummer}.pdf" if dossiernummer else "creditfile_rapport.pdf"
    pdf_pad = invoerpad.parent / pdf_naam

    print(f"  Genereren: {pdf_pad.name}")
    genereer_pdf(pdf_pad, bestandsnaam, personen, toestemmingen,
                 loans_df, scoring_df, bs_stats, bsd_stats, dossiernummer)
    return pdf_pad


def main():
    # Gebruik: python creditfile_analyse.py [map_of_bestand]
    # Zonder argument: zoekt in huidige map naar creditfile_*.xlsx
    if len(sys.argv) > 1:
        opgegeven = Path(sys.argv[1])
        if opgegeven.is_dir():
            zoekmap = opgegeven
            bestanden = sorted(zoekmap.glob("creditfile_*.xlsx"))
        elif opgegeven.is_file():
            bestanden = [opgegeven]
        else:
            print(f"Pad niet gevonden: {opgegeven}")
            sys.exit(1)
    else:
        zoekmap = Path(".")
        bestanden = sorted(zoekmap.glob("creditfile_*.xlsx"))

    if not bestanden:
        print("Geen creditfile_*.xlsx bestanden gevonden.")
        print("Zorg dat de bestanden de naam 'creditfile_<dossiernummer>.xlsx' hebben.")
        sys.exit(1)

    print(f"{len(bestanden)} bestand(en) gevonden.")
    geslaagd, mislukt = [], []

    for bestand in bestanden:
        try:
            pdf_pad = verwerk_bestand(bestand)
            geslaagd.append(pdf_pad)
        except Exception as e:
            print(f"  FOUT bij {bestand.name}: {e}")
            mislukt.append(bestand)

    print(f"\n{'='*50}")
    print(f"Klaar. {len(geslaagd)} PDF(s) gegenereerd, {len(mislukt)} mislukt.")
    for p in geslaagd:
        print(f"  -> {p}")
    if mislukt:
        for p in mislukt:
            print(f"  MISLUKT: {p}")


if __name__ == "__main__":
    main()
