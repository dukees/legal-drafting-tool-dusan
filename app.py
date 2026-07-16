"""
Legal Drafting Tool — Streamlit UI
Pretraga modela (Haiku + Sonnet) -> izbor -> generisanje nacrta (Sonnet) -> Word download.
Kancelarija Vojvodić.
"""

import io
import json
import re
from pathlib import Path

import streamlit as st
import anthropic
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX

# ────────────────────────────────────────────────────────────────
# KONFIGURACIJA
# ────────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).parent
MODELI_DIR = BASE_DIR / "modeli"
INDEX_PATH = MODELI_DIR / "index.json"

PRAG = 85
RAZMAK = 10
HAIKU = "claude-haiku-4-5-20251001"
SONNET = "claude-sonnet-5"

KATEGORIJE = [
    "Isplata novca",
    "Nalog-zabrana-činjenje",
    "Poništaj-raskid",
    "Utvrđenje",
    "Porodični zahtev",
]
TIPOVI_STRANKE = ["Fizičko lice", "Pravno lice", "Preduzetnik"]
VRSTE_SUDA = ["Osnovni sud", "Privredni sud", "Viši sud", "Apelacioni sud", "Drugo"]

FAZA1_SYS_TMPL = """Ti si pravni bibliotekar za srpske pravne modele (tužbe, predlozi, žalbe).

Dobijaš KATALOG od {n} modela (id | naziv | tipovi petituma) i korisnikov opis slučaja.
Tvoj zadatak: vrati 25 do 40 ID-eva modela koji BI MOGLI odgovarati slučaju.

- Budi ŠIROK, ne uzak — bolje uključiti sumnjiv model nego ispustiti pravi. Rangiranje radi sledeći korak.
- Gledaj i naziv i tip petituma. Kategorija koju je korisnik izabrao je signal, ne tvrdi filter.
- Vrati ISKLJUČIVO JSON niz ID stringova, bez teksta: ["001","045","231",...]

KATALOG:
"""

FAZA2_SYS = """Ti si viši pravni savetnik. Rangiraš kandidate modela za korisnikov slučaj.

Dobijaš korisnikov UPIT (kategorija + opis) i listu KANDIDATA (puni zapisi: naziv, tip_petituma, fakticki_patterns, pravni_osnov, napomena).

Za svakog relevantnog kandidata daj skor poklapanja 0-100 na osnovu:
- POKLAPANJE TIPA PETITUMA (traži li korisnik isti tip zahteva) — najvažnije
- POKLAPANJE ČINJENIČNOG SCENARIJA (odgovaraju li fakticki_patterns / naziv opisu slučaja)
- PROCESNI KONTEKST (da li napomena/pretpostavke odgovaraju situaciji)

STROGO KALIBRIŠI. Kazni nesigurnost:
- 90-100: model gotovo tačno odgovara i tipom i činjenicama
- 70-89: dobar pogodak, manje razlike
- 40-69: delimično, koristan kao referenca
- ispod 40: slab pogodak
Bolje prijaviti 70 i biti u pravu nego 90 i pogrešiti. Ne naduvavaj skorove iz uljudnosti.

Vrati ISKLJUČIVO JSON niz, sortiran po skoru opadajuće, najviše 8 stavki:
[{"id":"045","skor":92,"zasto":"kratko obrazloženje"}, ...]
Bez teksta van JSON-a."""

GEN_SYS = """Ti si iskusan srpski advokat koji piše NACRT pravnog podneska.

Dobijaš:
1. PODATKE O PREDMETU (sud, stranke, vrednost spora) i ČINJENIČNI OPIS slučaja
2. Jedan ili više MODELA (pun tekst postojećih tužbi) kao osnovu

Napiši nacrt tako što strukturu i pravnu argumentaciju PRIMARNOG modela popuniš podacima o predmetu i činjenicama iz opisa.

STROGA PRAVILA:
- Ugradi SVE relevantne podatke na prava mesta: sud, stranke (ime/naziv, tip, adresa ako je data), datumi, iznosi, opis događaja, dokazi.
- NIKAD ne izmišljaj činjenice kojih nema u opisu. Gde podatak nedostaje, upiši oznaku [nedostaje: šta] — npr. [nedostaje: JMBG tuženog], [nedostaje: adresa tužioca], [nedostaje: datum događaja]. Bolje prazno i obeleženo nego izmišljeno. Ovo je najvažnije pravilo: izmišljena činjenica u tužbi je gora od praznog polja.
- Iznose nematerijalne štete (fizički bolovi, strah, umanjenje životne aktivnosti) NE određuj sam — njih procenjuje sud na osnovu veštačenja; ostavi [nedostaje: iznos].
- Zadrži PRAVNI OSNOV i PETITUM iz modela; prilagodi ih činjenicama slučaja.
- Zadrži strukturu srpskog podneska: zaglavlje (sud, tužilac, tuženi, vrednost spora), činjenični deo sa dokaznim predlozima, pravni osnov, petitum, mesto/datum/potpis.
- Piši latinicom, ekavicom, formalnim pravničkim stilom.

AKO DOBIJEŠ VIŠE MODELA:
- Primarni (prvi) je kostur. Ostale koristi kao dopunu za sekcije kojih u primarnom nema.
- Integriši ih glatko u jedan koherentan tekst — BEZ oznaka odakle koji deo dolazi.
- Na SAM VRH stavi upozorenje: "NAPOMENA: Ovaj nacrt je kombinacija više modela jer u bazi nema jednog tačnog. Obavezno proveri pravni osnov i petitum pre upotrebe."

Vrati SAMO tekst nacrta, bez uvodnih komentara o tome šta si uradio."""


# ────────────────────────────────────────────────────────────────
# POMOĆNE FUNKCIJE
# ────────────────────────────────────────────────────────────────
@st.cache_resource
def get_client():
    api_key = st.secrets.get("ANTHROPIC_API_KEY")
    if not api_key:
        st.error("ANTHROPIC_API_KEY nije podešen u secrets.toml (lokalno) ili u Streamlit Cloud dashboard-u.")
        st.stop()
    return anthropic.Anthropic(api_key=api_key)


@st.cache_data
def load_index():
    if not INDEX_PATH.exists():
        st.error(f"index.json nije pronađen na {INDEX_PATH}. Proveri da li je folder 'modeli' u repou.")
        st.stop()
    index = json.loads(INDEX_PATH.read_text(encoding="utf-8"))
    index_by_id = {e["id"]: e for e in index}
    katalog = "\n".join(
        f'{e["id"]} | {e["naziv"]} | {",".join(e.get("tip_petituma", []))}'
        for e in index
    )
    return index, index_by_id, katalog


def _tekst(resp):
    return "".join(b.text for b in resp.content if getattr(b, "type", None) == "text")


def _arr(raw):
    raw = raw.strip()
    s, e = raw.find("["), raw.rfind("]")
    return raw[s:e + 1] if (s != -1 and e != -1 and e > s) else raw


def _read_txt(fp):
    for enc in ("utf-8", "cp1250"):
        try:
            return Path(fp).read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return Path(fp).read_text(encoding="latin-1")


def faza1(client, upit, katalog, index_by_id, n):
    resp = client.messages.create(
        model=HAIKU, max_tokens=800,
        system=[{"type": "text", "text": FAZA1_SYS_TMPL.format(n=n) + katalog,
                 "cache_control": {"type": "ephemeral"}}],
        messages=[{"role": "user", "content": upit}],
    )
    ids = json.loads(_arr(_tekst(resp)))
    return [i for i in ids if i in index_by_id]


def faza2(client, upit, ids, index_by_id):
    zapisi = [index_by_id[i] for i in ids]
    resp = client.messages.create(
        model=SONNET, max_tokens=3000,
        system=[{"type": "text", "text": FAZA2_SYS}],
        messages=[{"role": "user", "content":
                   f"UPIT:\n{upit}\n\nKANDIDATI:\n{json.dumps(zapisi, ensure_ascii=False)}"}],
    )
    sirovo = _tekst(resp)
    try:
        rang = json.loads(_arr(sirovo))
    except json.JSONDecodeError:
        st.warning("Rangiranje odsečeno/neispravno. Pokušaj sa kraćim ili preciznijim opisom.")
        return []
    rang.sort(key=lambda r: r.get("skor", 0), reverse=True)
    return rang


def generisi_draft(client, upit_full, ids, index_by_id):
    modeli = [index_by_id[i] for i in ids]
    delovi = []
    for i, m in enumerate(modeli):
        tekst = _read_txt(MODELI_DIR / m["filename"])
        uloga = "PRIMARNI MODEL (kostur)" if i == 0 else f"DOPUNSKI MODEL {i}"
        delovi.append(f"=== {uloga}: {m['naziv']} ===\n{tekst}")
    modeli_blok = "\n\n".join(delovi)

    resp = client.messages.create(
        model=SONNET, max_tokens=8000,
        system=[{"type": "text", "text": GEN_SYS}],
        messages=[{"role": "user", "content": f"{upit_full}\n\n{modeli_blok}"}],
    )
    return _tekst(resp)


def _je_naslov(l):
    return (not any(c.islower() for c in l)) and any(c.isupper() for c in l) and len(l) < 60


def napravi_docx_bytes(draft_text):
    doc = Document()
    st_ = doc.styles["Normal"]
    st_.font.name = "Times New Roman"
    st_.font.size = Pt(12)
    for sirova in draft_text.split("\n"):
        l = sirova.strip()
        if not l:
            doc.add_paragraph()
            continue
        p = doc.add_paragraph()
        if l.startswith("NAPOMENA"):
            p.add_run(l).italic = True
            continue
        if _je_naslov(l):
            p.add_run(l).bold = True
            if any(k in l for k in ("SUD", "PRESUD", "TUŽB")):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            continue
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for d in re.split(r"(\[nedostaje:[^\]]*\])", l):
            if not d:
                continue
            run = p.add_run(d)
            if d.startswith("[nedostaje:"):
                run.font.highlight_color = WD_COLOR_INDEX.YELLOW
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def formatiraj_draft_za_prikaz(text):
    """Zameni [nedostaje: ...] markdown highlight-om za prikaz u UI."""
    return re.sub(r"(\[nedostaje:[^\]]*\])", r"**:orange[\1]**", text)


def stranke_blok(naziv_grupe, stranke):
    linije = [f"{naziv_grupe}:"]
    for s in stranke:
        if s["ime"].strip():
            linije.append(f"  - {s['ime']} ({s['tip']})")
    return "\n".join(linije) if len(linije) > 1 else f"{naziv_grupe}: [nedostaje]"


# ────────────────────────────────────────────────────────────────
# SESSION STATE
# ────────────────────────────────────────────────────────────────
if "stage" not in st.session_state:
    st.session_state.stage = "intake"
if "rang" not in st.session_state:
    st.session_state.rang = []
if "upit_puno" not in st.session_state:
    st.session_state.upit_puno = ""
if "draft" not in st.session_state:
    st.session_state.draft = ""
if "stanje" not in st.session_state:
    st.session_state.stanje = ""


def resetuj():
    st.session_state.stage = "intake"
    st.session_state.rang = []
    st.session_state.upit_puno = ""
    st.session_state.draft = ""
    st.session_state.stanje = ""


# ────────────────────────────────────────────────────────────────
# UI
# ────────────────────────────────────────────────────────────────
st.set_page_config(page_title="Legal Drafting Tool", page_icon="⚖️", layout="centered")
st.title("⚖️ Generator nacrta tužbi")
st.caption("Kancelarija Vojvodić — retrieval + generisanje nacrta iz baze od 569 modela")

index, index_by_id, katalog = load_index()
client = get_client()

# ── EKRAN 1: UNOS ────────────────────────────────────────────────
if st.session_state.stage == "intake":
    st.subheader("1. Podaci o predmetu")

    st.selectbox("Vrsta dokumenta", ["Tužba"], disabled=True)
    kategorija = st.selectbox("Kategorija zahteva", KATEGORIJE)

    col1, col2 = st.columns([2, 1])
    with col1:
        naziv_suda = st.text_input("Naziv nadležnog suda", placeholder="npr. Osnovni sud u Novom Sadu")
    with col2:
        vrsta_suda = st.selectbox("Vrsta suda", VRSTE_SUDA)

    st.markdown("**Tužilac(i)**")
    broj_tuzilaca = st.number_input("Broj tužilaca", min_value=1, max_value=5, value=1, key="broj_tuz")
    tuzioci = []
    for i in range(broj_tuzilaca):
        c1, c2 = st.columns([2, 1])
        ime = c1.text_input(f"Ime/naziv tužioca {i+1}", key=f"tuz_ime_{i}")
        tip = c2.selectbox(f"Tip {i+1}", TIPOVI_STRANKE, key=f"tuz_tip_{i}")
        tuzioci.append({"ime": ime, "tip": tip})

    st.markdown("**Tuženi**")
    broj_tuzenih = st.number_input("Broj tuženih", min_value=1, max_value=5, value=1, key="broj_tuzen")
    tuzeni = []
    for i in range(broj_tuzenih):
        c1, c2 = st.columns([2, 1])
        ime = c1.text_input(f"Ime/naziv tuženog {i+1}", key=f"tuzen_ime_{i}")
        tip = c2.selectbox(f"Tip {i+1}", TIPOVI_STRANKE, key=f"tuzen_tip_{i}")
        tuzeni.append({"ime": ime, "tip": tip})

    vrednost_spora = st.text_input("Vrednost spora (opciono)", placeholder="npr. 500.000 RSD")

    opis = st.text_area(
        "Detaljan činjenični opis slučaja *",
        height=200,
        placeholder=(
            "Opiši detaljno: ko je kome šta dužan/učinio, kada se desilo, koliki je iznos ili šteta, "
            "kojim dokazima raspolažeš (ugovor, priznanica, svedoci, veštačenje...). "
            "Što detaljniji opis, to bolji nacrt — ovo polje direktno određuje kvalitet drafta."
        ),
    )

    obavezna_polja_ok = bool(naziv_suda.strip()) and bool(opis.strip()) and all(t["ime"].strip() for t in tuzioci) and all(t["ime"].strip() for t in tuzeni)

    if st.button("🔎 Pokreni pretragu", type="primary", disabled=not obavezna_polja_ok):
        upit = f"KATEGORIJA: {kategorija}\nOPIS: {opis}"
        with st.spinner("Faza 1 (Haiku) — biram kandidate..."):
            ids = faza1(client, upit, katalog, index_by_id, len(index))
        if not ids:
            st.error("Nijedan kandidat nije pronađen. Pokušaj sa drugačijim opisom.")
        else:
            with st.spinner(f"Faza 2 (Sonnet) — rangiram {len(ids)} kandidata..."):
                rang = faza2(client, upit, ids, index_by_id)
            if not rang:
                st.error("Nema rezultata rangiranja — pokušaj ponovo.")
            else:
                st.session_state.rang = rang
                ts = rang[0]["skor"]
                drugi = rang[1]["skor"] if len(rang) > 1 else 0
                st.session_state.stanje = (
                    "nesigurno" if ts < PRAG else ("auto" if (ts - drugi) >= RAZMAK else "varijante")
                )
                # sačuvaj sve podatke o predmetu za kasnije generisanje drafta
                puni_podaci = (
                    f"KATEGORIJA: {kategorija}\n"
                    f"SUD: {naziv_suda} ({vrsta_suda})\n"
                    f"{stranke_blok('TUŽIOCI', tuzioci)}\n"
                    f"{stranke_blok('TUŽENI', tuzeni)}\n"
                    f"VREDNOST SPORA: {vrednost_spora or '[nedostaje]'}\n"
                    f"ČINJENIČNI OPIS:\n{opis}"
                )
                st.session_state.upit_puno = puni_podaci
                st.session_state.stage = "rezultati"
                st.rerun()

    if not obavezna_polja_ok:
        st.caption("⚠️ Popuni sud, sve stranke (ime) i opis da bi dugme bilo aktivno.")

# ── EKRAN 2: REZULTATI ───────────────────────────────────────────
elif st.session_state.stage == "rezultati":
    rang = st.session_state.rang
    stanje = st.session_state.stanje
    ts = rang[0]["skor"]

    st.subheader("2. Rezultati pretrage")

    if stanje == "auto":
        st.success(f"✅ AUTOMATSKI IZBOR — {ts}% poklapanja")
        prikaz = rang[:1] + rang[1:5]
        istaknuti = {rang[0]["id"]}
    elif stanje == "varijante":
        bliske = [r for r in rang if ts - r["skor"] <= RAZMAK]
        st.info(f"🔀 VIŠE DOBRIH MODELA ({len(bliske)}) — izaberi varijantu koja odgovara")
        prikaz = rang[:5]
        istaknuti = {r["id"] for r in bliske}
    else:
        st.warning(f"🔎 MAŠINA NIJE SIGURNA (najbolji tek {ts}%) — pregledaj, izaberi ili kombinuj")
        prikaz = rang[:5]
        istaknuti = set()

    st.markdown("Izaberi jedan model, ili više za kombinaciju (prvi selektovan = kostur):")

    izbori = []
    for i, r in enumerate(prikaz):
        e = index_by_id[r["id"]]
        naglasak = "⭐ " if r["id"] in istaknuti else ""
        with st.container(border=True):
            checked = st.checkbox(
                f"{naglasak}[{r['skor']}%] {e['naziv']}",
                key=f"sel_{r['id']}",
            )
            if r.get("zasto"):
                st.caption(r["zasto"])
            if checked:
                izbori.append(r["id"])

    col1, col2 = st.columns([1, 1])
    with col1:
        if st.button("← Nazad na unos"):
            resetuj()
            st.rerun()
    with col2:
        if st.button("📄 Generiši nacrt", type="primary", disabled=not izbori):
            with st.spinner(f"Generišem nacrt iz {len(izbori)} model(a)..."):
                draft = generisi_draft(client, st.session_state.upit_puno, izbori, index_by_id)
            st.session_state.draft = draft
            st.session_state.stage = "draft"
            st.rerun()

    if not izbori:
        st.caption("⚠️ Izaberi bar jedan model da aktiviraš generisanje.")

# ── EKRAN 3: DRAFT + PREUZIMANJE ─────────────────────────────────
elif st.session_state.stage == "draft":
    st.subheader("3. Nacrt dokumenta")

    if "NAPOMENA" in st.session_state.draft[:200]:
        st.warning("Ovo je kombinacija više modela — obavezno proveri pravni osnov i petitum pre upotrebe.")

    st.markdown(formatiraj_draft_za_prikaz(st.session_state.draft))

    st.divider()
    ime_fajla = st.text_input("Ime fajla za preuzimanje", value="nacrt_tuzbe")
    docx_bytes = napravi_docx_bytes(st.session_state.draft)

    col1, col2 = st.columns([1, 1])
    with col1:
        if st.button("← Nazad na rezultate"):
            st.session_state.stage = "rezultati"
            st.rerun()
    with col2:
        st.download_button(
            "⬇️ Preuzmi kao Word (.docx)",
            data=docx_bytes,
            file_name=f"{ime_fajla or 'nacrt'}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )

    if st.button("🔄 Novi predmet"):
        resetuj()
        st.rerun()
