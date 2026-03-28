"""
streamlit_app.py
----------------
Webinterface voor creditfile_analyse.py
Sleep een creditfile_*.xlsx bestand in de upload zone
en download het gegenereerde PDF rapport.

Vereisten (requirements.txt):
    streamlit
    pandas
    openpyxl
    reportlab
"""

import streamlit as st
import tempfile
import shutil
from pathlib import Path

# Importeer de verwerkingsfuncties uit het bestaande script
from creditfile_analyse import (
    lees_bestand,
    verwerk_general,
    verwerk_loans,
    verwerk_scoring,
    verwerk_bankstatement,
    verwerk_bankdetails,
    genereer_pdf,
)

# ---------------------------------------------------------------------------
# Pagina-instellingen
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="Creditfile Analyse",
    page_icon="📄",
    layout="centered",
)

st.title("📄 Creditfile Analyse")
st.markdown("Sleep een **creditfile Excel-bestand** hieronder of klik om te uploaden.")

# ---------------------------------------------------------------------------
# Bestand uploaden
# ---------------------------------------------------------------------------

uploaded_file = st.file_uploader(
    label="Selecteer creditfile_*.xlsx",
    type=["xlsx"],
    help="Het bestand moet de naam creditfile_<dossiernummer>.xlsx hebben.",
)

if uploaded_file is not None:
    bestandsnaam = uploaded_file.name

    # Dossiernummer uit bestandsnaam halen
    stam = Path(bestandsnaam).stem
    dossiernummer = stam.split("_", 1)[1] if "_" in stam else ""

    st.info(f"Bestand: **{bestandsnaam}**  |  Dossiernummer: **{dossiernummer or 'onbekend'}**")

    if st.button("📊 Genereer rapport", type="primary"):
        with st.spinner("Bezig met verwerken..."):
            try:
                # Schrijf upload naar tijdelijke map
                with tempfile.TemporaryDirectory() as tmpdir:
                    invoerpad = Path(tmpdir) / bestandsnaam
                    invoerpad.write_bytes(uploaded_file.getvalue())

                    # Verwerk het bestand
                    sheets = lees_bestand(invoerpad)
                    personen, toestemmingen = verwerk_general(sheets)
                    loans_df = verwerk_loans(sheets)
                    scoring_df = verwerk_scoring(sheets)
                    _bs_df, bs_stats = verwerk_bankstatement(sheets)
                    _bsd_df, bsd_stats = verwerk_bankdetails(sheets)

                    # Genereer PDF
                    pdf_naam = f"creditfile_rapport_{dossiernummer}.pdf" if dossiernummer else "creditfile_rapport.pdf"
                    pdf_pad = Path(tmpdir) / pdf_naam

                    genereer_pdf(
                        pdf_pad, bestandsnaam,
                        personen, toestemmingen,
                        loans_df, scoring_df,
                        bs_stats, bsd_stats,
                        dossiernummer,
                    )

                    # Lees PDF in geheugen vóór temp map verdwijnt
                    pdf_bytes = pdf_pad.read_bytes()

                st.success("✅ Rapport succesvol gegenereerd!")

                # Downloadknop
                st.download_button(
                    label="⬇️ Download PDF rapport",
                    data=pdf_bytes,
                    file_name=pdf_naam,
                    mime="application/pdf",
                )

            except Exception as e:
                st.error(f"❌ Fout tijdens verwerking: {e}")

# ---------------------------------------------------------------------------
# Footer
# ---------------------------------------------------------------------------

st.markdown("---")
st.caption("Creditfile Analyse Tool — developed by NTR - intern gebruik")
