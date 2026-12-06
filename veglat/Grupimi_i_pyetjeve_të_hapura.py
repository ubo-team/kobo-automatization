"""Grupimi i pyetjeve të hapura: tani bëhet në platformën UBO Research (Veglat › Kodo një skedar).

Pronari, 6 dhjetor 2026: "we need overall consistency across tools" dhe "yes" për ta zëvendësuar këtë faqe me një lidhje.
Platforma ka një motor të vetëm kodimi për skedarët e ngarkuar dhe për studimet, ndaj kjo vegël nuk mban më një kopje të dytë.
Kodi i mëparshëm mbetet në historinë e Git-it (commit 007ad49).
"""
import streamlit as st
import ubo_ui

st.set_page_config(layout="centered")

# Adresa e platformës; mund të ndryshohet me PLATFORM_URL te secrets (p.sh. për serverin e testit).
try:
    BASE = str(st.secrets.get("PLATFORM_URL", "https://research.uboconsulting.com"))
except Exception:                       # pa skedar secrets
    BASE = "https://research.uboconsulting.com"
CODE_FILE_URL = BASE.rstrip("/") + "/tools/code-file"

with ubo_ui.card("Kjo vegël tani është në platformën UBO Research", key="grupimi_platforma"):
    st.markdown(
        "Përgjigjet e hapura grupohen tani te **Veglat › Kodo një skedar** në platformën UBO Research, "
        "me të njëjtin motor që kodon përgjigjet brenda studimeve."
    )
    st.markdown(
        "- Ngarkoni skedarin si më parë (Excel, CSV ose SPSS).\n"
        "- Te **Kodo të gjitha** zgjidhni nga vijnë kodet: Claude i krijon, kodet e një rrethi të mëparshëm të së njëjtës pyetje, "
        "ose lista juaj (e ngjitur ose nga një skedar).\n"
        "- Përgjigjet që nuk i përshtaten asnjë kodi marrin një kod të ri kur të paktën 3 (ose sa zgjidhni ju) e ndajnë; "
        "çdo kod i ri pret kontrollin tuaj.\n"
        "- Përgjigjet me shumë tema marrin më shumë se një kod, dhe pyetjet vijuese lexohen bashkë me pyetjen e tyre.\n"
        "- Shkarkoni skedarin e kodifikuar në Excel ose SPSS."
    )
    st.link_button("Hap Kodo një skedar", CODE_FILE_URL, type="primary", icon=":material/open_in_new:")
    st.caption("Hyni me llogarinë tuaj të platformës. Nëse nuk keni llogari, kërkojeni te administratori.")
