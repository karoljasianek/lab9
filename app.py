"""Analiza KPI meczu piłkarskiego – interaktywny dashboard w Streamlit.

Uruchomienie:  streamlit run app.py
"""

import io
import re
from datetime import date
from pathlib import Path

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Analiza KPI meczu", page_icon="⚽", layout="wide")

DOMYSLNY_PLIK = Path(__file__).parent / "zdarzenia z meczu.xlsx"

KOLOR_STATUSU = {
    "✅ Zrealizowany": "#2e7d32",
    "⚠️ Blisko celu": "#f9a825",
    "❌ Poniżej celu": "#c62828",
}
NIEBIESKI = "#1f4e9c"
ZOLTY = "#e0a800"

REZ_UDANE = {"Celne", "Celny", "Celny (Gol)", "Udany"}
REZ_NIEUDANE = {"Niecelne", "Niecelny", "Niecelny (Poprzeczka)", "Nieudany", "Zablokowany"}

# Kolumny po których rozpoznajemy arkusze (nazwy arkuszy w pliku są generyczne).
WYMAGANE = {
    "fakty": {"id_rekordu", "id_okna", "minuta", "id_typu", "id_strefy", "rezultat", "liczba",
              "xG", "xGOT", "xA", "xGOT_przeciw", "sekundy_posiadania"},
    "okna": {"id_okna", "nr_okna", "okno_czasowe", "czas_trwania_min", "sekundy_meczu", "polowa", "faza_gry"},
    "typy": {"id_typu", "typ_zdarzenia", "kategoria", "typ_wskaznika"},
    "strefy": {"id_strefy", "strefa", "tercja_boiska"},
    "cele": {"id_celu", "wskaznik", "wartosc_docelowa", "jednostka", "zalozenie_modelu_gry"},
}
NAZWY_TABEL = {
    "fakty": "Zdarzenia_meczu (fakty)",
    "okna": "Okienka_czasowe (wymiar)",
    "typy": "Typy_zdarzen (wymiar)",
    "strefy": "Strefy (wymiar)",
    "cele": "Cele_KPI (referencyjna)",
    "info": "Informacje o projekcie",
}


# ----------------------------------------------------------------------------
# 1. IMPORT I PRZYGOTOWANIE DANYCH
# ----------------------------------------------------------------------------
@st.cache_data
def wczytaj_arkusze(dane: bytes):
    arkusze = pd.read_excel(io.BytesIO(dane), sheet_name=None)
    tabele, zrodla = {}, {}
    for nazwa, df in arkusze.items():
        df = df.copy()
        df.columns = [str(c).strip() for c in df.columns]
        kolumny = set(df.columns)
        for klucz, wymagane in WYMAGANE.items():
            if klucz not in tabele and wymagane <= kolumny:
                tabele[klucz], zrodla[klucz] = df, nazwa
                break
        else:
            if "Informacja" in kolumny:
                tabele["info"], zrodla["info"] = df, nazwa
    return tabele, zrodla


def przygotuj(tabele):
    """Czyszczenie, kontrola jakości i budowa płaskiego modelu (fakty + wymiary)."""
    kontrole = []

    f = tabele["fakty"].copy()
    okna = tabele["okna"].copy()
    typy = tabele["typy"].copy()
    strefy = tabele["strefy"].copy()

    for df in (f, okna, typy, strefy):
        for c in df.select_dtypes(include=["object", "string"]).columns:
            df[c] = df[c].astype(str).str.strip()

    num = ["minuta", "liczba", "xG", "xGOT", "xA", "xGOT_przeciw", "sekundy_posiadania"]
    f[num] = f[num].apply(pd.to_numeric, errors="coerce")
    braki = int(f[num].isna().sum().sum())
    f[num] = f[num].fillna(0)
    kontrole.append(("Brakujące wartości liczbowe (zastąpione 0)", braki, braki == 0))

    duplikaty = int(f.duplicated("id_rekordu").sum())
    f = f.drop_duplicates("id_rekordu")
    kontrole.append(("Zduplikowane id_rekordu (usunięte)", duplikaty, duplikaty == 0))

    ujemne = int((f[num] < 0).sum().sum())
    kontrole.append(("Ujemne wartości liczbowe", ujemne, ujemne == 0))

    for kol, wym, nazwa in [("id_okna", okna, "Okienka_czasowe"), ("id_typu", typy, "Typy_zdarzen"),
                            ("id_strefy", strefy, "Strefy")]:
        sieroty = sorted(set(f[kol]) - set(wym[kol]))
        kontrole.append((f"Klucze {kol} bez pary w {nazwa}", len(sieroty) if sieroty else 0, not sieroty))

    zakres = okna["okno_czasowe"].str.extract(r"(\d+)\D+(\d+)").astype(int)
    okna["min_od"], okna["min_do"] = zakres[0], zakres[1]
    okna["doliczony"] = okna["okno_czasowe"].str.contains(r"\+")
    okna = okna.sort_values("nr_okna").reset_index(drop=True)
    okna["etykieta"] = okna["id_okna"] + " · " + okna["okno_czasowe"]

    m = (f.merge(okna, on="id_okna", how="left")
          .merge(typy, on="id_typu", how="left")
          .merge(strefy, on="id_strefy", how="left"))
    poza = m[(m["minuta"] < m["min_od"]) | ((m["minuta"] > m["min_do"]) & ~m["doliczony"])]
    kontrole.append(("Minuta zdarzenia poza zakresem okienka", len(poza), poza.empty))

    nieznane = sorted(set(m["rezultat"]) - REZ_UDANE - REZ_NIEUDANE - {"Brak"})
    kontrole.append(("Nierozpoznane wartości w kolumnie rezultat", len(nieznane), not nieznane))

    m["wynik"] = np.select([m["rezultat"].isin(REZ_UDANE), m["rezultat"].isin(REZ_NIEUDANE)],
                           ["Udane", "Nieudane"], default="—")
    return m, okna, typy, strefy, kontrole


def info_meczu(tabele):
    opis = {}
    if "info" in tabele:
        inf = tabele["info"]
        opis = dict(zip(inf.iloc[:, 0].astype(str), inf.iloc[:, 1].astype(str)))
    projekt = opis.get("Projekt", "Analiza KPI meczu piłkarskiego")
    trafienie = re.search(r"\((.+?)\s+(\d+):(\d+),\s*(.+?),\s*(.+)\)", projekt)
    if trafienie:
        druzyny, g1, g2, data_m, rozgrywki = trafienie.groups()
        return {"druzyny": druzyny, "wynik": f"{g1}:{g2}", "data": data_m, "rozgrywki": rozgrywki, "opis": opis}
    return {"druzyny": projekt, "wynik": "", "data": "", "rozgrywki": "", "opis": opis}


# ----------------------------------------------------------------------------
# 2. KPI (odpowiedniki miar DAX)
# ----------------------------------------------------------------------------
def suma(d, typ, rez=None):
    d = d[d["id_typu"] == typ]
    if rez is not None:
        d = d[d["rezultat"].isin(rez)]
    return float(d["liczba"].sum())


def proc(d, typ, rez):
    mianownik = suma(d, typ)
    return suma(d, typ, rez) / mianownik if mianownik else np.nan


def dax_proc(nazwa, typ, rez):
    lista = ", ".join(f'"{r}"' for r in rez)
    return (f"{nazwa} =\nDIVIDE(\n"
            f"    CALCULATE(SUM(Zdarzenia_meczu[liczba]),\n"
            f"        Typy_zdarzen[typ_zdarzenia] = \"{typ}\",\n"
            f"        Zdarzenia_meczu[rezultat] IN {{ {lista} }}),\n"
            f"    CALCULATE(SUM(Zdarzenia_meczu[liczba]),\n"
            f"        Typy_zdarzen[typ_zdarzenia] = \"{typ}\")\n)")


def dax_suma(nazwa, typ):
    return (f"{nazwa} =\nCALCULATE(SUM(Zdarzenia_meczu[liczba]),\n"
            f"    Typy_zdarzen[typ_zdarzenia] = \"{typ}\")")


# rodzaj: pct – odsetek; count – wartość sumowalna (cel skalowany do długości okna); ratio – iloraz
KPI_DEF = [
    dict(id="C01", nazwa="Skuteczność podań %", grupa="Model gry", rodzaj="pct", kierunek="max", cel=0.82,
         opis="Celne podania / wszystkie podania (typ Podanie).",
         f=lambda d, s: proc(d, "T01", ["Celne"]),
         dax=dax_proc("Skuteczność podań %", "Podanie", ["Celne"])),
    dict(id="C02", nazwa="Celność strzałów %", grupa="Model gry", rodzaj="pct", kierunek="max", cel=0.40,
         opis="Strzały celne (z golem) / wszystkie strzały. Zablokowane i w poprzeczkę = niecelne.",
         f=lambda d, s: proc(d, "T05", ["Celny", "Celny (Gol)"]),
         dax=dax_proc("Celność strzałów %", "Strzał", ["Celny", "Celny (Gol)"])),
    dict(id="C03", nazwa="Skuteczność odbiorów %", grupa="Model gry", rodzaj="pct", kierunek="max", cel=0.65,
         opis="Udane próby odbioru / wszystkie próby odbioru.",
         f=lambda d, s: proc(d, "T12", ["Udany"]),
         dax=dax_proc("Skuteczność odbiorów %", "Próba odbioru", ["Udany"])),
    dict(id="C04", nazwa="Posiadanie piłki %", grupa="Model gry", rodzaj="pct", kierunek="max", cel=0.45,
         opis="Sekundy posiadania / czas gry w wybranych okienkach.",
         f=lambda d, s: d["sekundy_posiadania"].sum() / s if s else np.nan,
         dax=("Posiadanie piłki % =\nDIVIDE(\n    SUM(Zdarzenia_meczu[sekundy_posiadania]),\n"
              "    SUM(Okienka_czasowe[sekundy_meczu])\n)")),
    dict(id="C05", nazwa="Podania w tercję ataku %", grupa="Model gry", rodzaj="pct", kierunek="max", cel=0.72,
         opis="Celne podania w strefę obrony rywala / wszystkie takie podania.",
         f=lambda d, s: proc(d, "T03", ["Celne"]),
         dax=dax_proc("Podania w tercję ataku %", "Podanie w strefę obrony", ["Celne"])),
    dict(id="D01", nazwa="Celność długich podań %", grupa="Cele własne", rodzaj="pct", kierunek="max", cel=0.50,
         opis="Celne długie podania / wszystkie długie podania.",
         f=lambda d, s: proc(d, "T02", ["Celne"]),
         dax=dax_proc("Celność długich podań %", "Długie podanie", ["Celne"])),
    dict(id="D02", nazwa="Celność dośrodkowań %", grupa="Cele własne", rodzaj="pct", kierunek="max", cel=0.30,
         opis="Celne dośrodkowania / wszystkie dośrodkowania.",
         f=lambda d, s: proc(d, "T04", ["Celne"]),
         dax=dax_proc("Celność dośrodkowań %", "Dośrodkowanie", ["Celne"])),
    dict(id="D03", nazwa="xG (gole oczekiwane)", grupa="Cele własne", rodzaj="count", kierunek="max", cel=1.50,
         dec=2, opis="Suma xG ze strzałów.",
         f=lambda d, s: d["xG"].sum(), dax="xG = SUM(Zdarzenia_meczu[xG])"),
    dict(id="D04", nazwa="Strzały", grupa="Cele własne", rodzaj="count", kierunek="max", cel=12,
         opis="Liczba strzałów.", f=lambda d, s: suma(d, "T05"), dax=dax_suma("Strzały", "Strzał")),
    dict(id="D05", nazwa="Wielkie szanse", grupa="Cele własne", rodzaj="count", kierunek="max", cel=3,
         opis="Liczba wielkich szans.", f=lambda d, s: suma(d, "T06"),
         dax=dax_suma("Wielkie szanse", "Wielka szansa")),
    dict(id="D06", nazwa="xG na strzał", grupa="Cele własne", rodzaj="ratio", kierunek="max", cel=0.15, dec=2,
         opis="Średnia jakość sytuacji: xG / liczba strzałów.",
         f=lambda d, s: d["xG"].sum() / suma(d, "T05") if suma(d, "T05") else np.nan,
         dax="xG na strzał = DIVIDE([xG], [Strzały])"),
    dict(id="D07", nazwa="xGOT rywala", grupa="Cele własne", rodzaj="count", kierunek="min", cel=1.20, dec=2,
         opis="Jakość celnych strzałów rywala (xGOT przeciw) – im mniej, tym lepiej.",
         f=lambda d, s: d["xGOT_przeciw"].sum(), dax="xGOT rywala = SUM(Zdarzenia_meczu[xGOT_przeciw])"),
    dict(id="D08", nazwa="Odzyskania piłki", grupa="Cele własne", rodzaj="count", kierunek="max", cel=25,
         opis="Przechwyty + udane odbiory.",
         f=lambda d, s: suma(d, "T15") + suma(d, "T12", ["Udany"]),
         dax=("Odzyskania piłki =\nCALCULATE(SUM(Zdarzenia_meczu[liczba]), Typy_zdarzen[typ_zdarzenia] = \"Przechwyt\")\n"
              "+ CALCULATE(SUM(Zdarzenia_meczu[liczba]), Typy_zdarzen[typ_zdarzenia] = \"Próba odbioru\",\n"
              "    Zdarzenia_meczu[rezultat] = \"Udany\")")),
    dict(id="D09", nazwa="Wybicia", grupa="Cele własne", rodzaj="count", kierunek="min", cel=25,
         opis="Wybicia piłki – mniej = więcej kontrolowanego wyprowadzenia.",
         f=lambda d, s: suma(d, "T14"), dax=dax_suma("Wybicia", "Wybicie")),
    dict(id="D10", nazwa="Faule", grupa="Cele własne", rodzaj="count", kierunek="min", cel=12,
         opis="Liczba fauli.", f=lambda d, s: suma(d, "T16"), dax=dax_suma("Faule", "Faul")),
]
KPI = {k["id"]: k for k in KPI_DEF}

REKOMENDACJE = {
    "C01": "Więcej bliskich opcji przy rozegraniu (trójkąty, schodzący środkowy pomocnik); gry 4v4+3 pod presją czasu.",
    "C02": "Selekcja strzałów: szukać pozycji w polu karnym zamiast uderzeń z dystansu; finalizacja po prostopadłych i wycofaniach.",
    "C03": "Lepszy timing doskoku i asekuracja drugiego zawodnika, żeby odbiór nie był pojedynkiem 1v1 bez wsparcia.",
    "C04": "Spokojniejsze utrzymanie piłki po odbiorze; zawodnicy do pierwszego podania zamiast długiego wybicia.",
    "C05": "Ruch bez piłki za linię obrony i między liniami, automatyzm 'trzeciego zawodnika' przy wejściu w tercję ataku.",
    "D01": "Ograniczyć długie podania bez przewagi albo zagrywać je w strefę, gdzie mamy zawodników do zbierania drugiej piłki.",
    "D02": "Wcześniejsze dośrodkowania w wolne pole i obsadzenie trzech stref w polu karnym (bliski słupek, środek, daleki).",
    "D03": "Tworzyć sytuacje w centralnej części pola karnego: wbiegnięcia w pole bramkowe i podania wycofane.",
    "D04": "Częściej kończyć akcje strzałem przy dobrej pozycji w strefie 11–20 m.",
    "D05": "Budować wielkie szanse przez podania prostopadłe i szybki atak w pierwszych sekundach po odbiorze.",
    "D06": "Mniej strzałów z dystansu, więcej z pola karnego – jakość sytuacji ważniejsza niż ich liczba.",
    "D07": "Blokowanie strzałów i kontrola strefy przed polem karnym; asekuracja przy stracie, by ograniczyć kontry.",
    "D08": "Wyżej ustawiony blok i pressing w 5 s po stracie zwiększą liczbę odzyskań.",
    "D09": "Wybicia zastąpić wyprowadzeniem: bramkarz i stoperzy jako opcja do gry; trening wychodzenia spod pressingu.",
    "D10": "Dyscyplina w pojedynkach – unikać fauli w strefie środkowej, które dają rywalowi stałe fragmenty gry.",
}


def oblicz_kpi(d, sekundy):
    return {k["id"]: k["f"](d, sekundy) for k in KPI_DEF}


def ocena(wartosc, cel, kierunek):
    if pd.isna(wartosc) or pd.isna(cel):
        return np.nan, "— brak danych"
    if kierunek == "max":
        realizacja = wartosc / cel if cel else np.nan
    else:
        realizacja = cel / wartosc if wartosc else 1.5
    if pd.isna(realizacja):
        return np.nan, "— brak danych"
    if realizacja >= 1:
        return realizacja, "✅ Zrealizowany"
    if realizacja >= 0.9:
        return realizacja, "⚠️ Blisko celu"
    return realizacja, "❌ Poniżej celu"


def fmt(wartosc, kpi_id):
    if pd.isna(wartosc):
        return "–"
    k = KPI[kpi_id]
    if k["rodzaj"] == "pct":
        return f"{wartosc:.1%}"
    return f"{wartosc:.{k.get('dec', 0)}f}"


def zestaw_wynikow(d, sekundy, cele, skala):
    """Tabela KPI: wartość, cel (przeskalowany dla wartości sumowalnych), realizacja, status."""
    wart = oblicz_kpi(d, sekundy)
    wiersze = []
    for k in KPI_DEF:
        cel = cele.loc[k["id"], "cel"]
        kier = cele.loc[k["id"], "kierunek"]
        cel_s = cel * skala if k["rodzaj"] == "count" else cel
        real, status = ocena(wart[k["id"]], cel_s, kier)
        wiersze.append(dict(id=k["id"], KPI=k["nazwa"], grupa=k["grupa"], wartosc=wart[k["id"]], cel=cel_s,
                            kierunek=kier, realizacja=real, status=status))
    return pd.DataFrame(wiersze)


def wyniki_okien(m, okna, cele, czas_meczu):
    wiersze = []
    for _, o in okna.iterrows():
        d = m[m["id_okna"] == o["id_okna"]]
        w = zestaw_wynikow(d, o["sekundy_meczu"], cele, o["czas_trwania_min"] / czas_meczu)
        w["id_okna"], w["okno"], w["faza_gry"], w["polowa"] = o["id_okna"], o["etykieta"], o["faza_gry"], o["polowa"]
        wiersze.append(w)
    return pd.concat(wiersze, ignore_index=True)


# ----------------------------------------------------------------------------
# DANE WEJŚCIOWE
# ----------------------------------------------------------------------------
with st.sidebar:
    st.header("⚽ Dane meczu")
    plik = st.file_uploader("Wczytaj własny plik .xlsx (opcjonalnie)", type=["xlsx"])
    if plik is not None:
        bajty, nazwa_pliku = plik.getvalue(), plik.name
    elif DOMYSLNY_PLIK.exists():
        bajty, nazwa_pliku = DOMYSLNY_PLIK.read_bytes(), DOMYSLNY_PLIK.name
    else:
        st.error("Brak pliku z danymi. Wczytaj plik .xlsx.")
        st.stop()
    st.caption(f"Źródło: **{nazwa_pliku}**")

tabele, zrodla = wczytaj_arkusze(bajty)
brakujace = [NAZWY_TABEL[k] for k in WYMAGANE if k not in tabele]
if brakujace:
    st.error("W pliku nie znaleziono tabel: " + ", ".join(brakujace))
    st.stop()

M, OKNA, TYPY, STREFY, KONTROLE = przygotuj(tabele)
MECZ = info_meczu(tabele)
CZAS_MECZU = float(OKNA["czas_trwania_min"].sum())

with st.sidebar:
    st.header("🔎 Filtry")
    polowa = st.radio("Zakres meczu", ["Cały mecz"] + sorted(OKNA["polowa"].unique()), horizontal=False)
    okna_dost = OKNA if polowa == "Cały mecz" else OKNA[OKNA["polowa"] == polowa]
    wybrane = st.multiselect("Okienka czasowe", okna_dost["etykieta"].tolist(), default=okna_dost["etykieta"].tolist())
    if not wybrane:
        st.warning("Wybierz co najmniej jedno okienko.")
        st.stop()
    OKNA_F = okna_dost[okna_dost["etykieta"].isin(wybrane)]
    M_F = M[M["id_okna"].isin(OKNA_F["id_okna"])]
    SEK_F = float(OKNA_F["sekundy_meczu"].sum())
    MIN_F = float(OKNA_F["czas_trwania_min"].sum())
    st.caption(f"Analizowany czas: **{MIN_F:.0f} z {CZAS_MECZU:.0f} min**. "
               "Cele dla wskaźników sumowalnych (xG, strzały, faule…) są skalowane proporcjonalnie do czasu.")

# ----------------------------------------------------------------------------
# NAGŁÓWEK
# ----------------------------------------------------------------------------
st.title("Analiza KPI meczu piłkarskiego")
st.markdown(f"### {MECZ['druzyny']}  **{MECZ['wynik']}**")
st.caption(" · ".join(x for x in [MECZ["rozgrywki"], MECZ["data"],
                                   "dashboard dla sztabu szkoleniowego (dane z analizy nagrania meczu)"] if x))

zakl = st.tabs(["📥 Dane i model", "📊 KPI", "🎯 Cele", "⏱️ Dynamika w okienkach", "🧭 Strefy i zdarzenia",
                "📝 Wnioski i rekomendacje"])

# ----------------------------------------------------------------------------
# 3. CELE (wypełniane jako pierwsze, bo inne zakładki z nich korzystają)
# ----------------------------------------------------------------------------
with zakl[2]:
    st.subheader("Wartości docelowe KPI")
    st.markdown("Cele **C01–C05** pochodzą z tabeli `Cele_KPI` (założenia modelu gry). Cele **D01–D10** "
                "ustalono samodzielnie. Wszystkie można zmienić w tabeli poniżej – dashboard przeliczy się od razu. "
                "Wartości procentowe podawaj w %, a pozostałe w jednostkach wskaźnika (dla całego meczu).")

    cele_plik = tabele["cele"].set_index("id_celu")
    baza = []
    for k in KPI_DEF:
        cel = float(cele_plik.loc[k["id"], "wartosc_docelowa"]) if k["id"] in cele_plik.index else k["cel"]
        zal = (str(cele_plik.loc[k["id"], "zalozenie_modelu_gry"]) if k["id"] in cele_plik.index
               else "Cel własny – " + k["opis"])
        baza.append({"id": k["id"], "Wskaźnik": k["nazwa"],
                     "Cel": round(cel * 100, 2) if k["rodzaj"] == "pct" else cel,
                     "Jednostka": "%" if k["rodzaj"] == "pct" else "wartość / mecz" if k["rodzaj"] == "count" else "wartość",
                     "Kierunek": "wyżej = lepiej" if k["kierunek"] == "max" else "niżej = lepiej",
                     "Źródło": "Cele_KPI" if k["id"] in cele_plik.index else "cel własny",
                     "Założenie": zal})
    baza = pd.DataFrame(baza)

    if st.button("↺ Przywróć domyślne cele"):
        st.session_state.pop("edytor_celow", None)
    edyt = st.data_editor(
        baza, key="edytor_celow", hide_index=True, width="stretch", disabled=["id", "Wskaźnik", "Jednostka", "Źródło"],
        column_config={
            "Cel": st.column_config.NumberColumn(min_value=0.0, step=0.01, format="%.2f"),
            "Kierunek": st.column_config.SelectboxColumn(options=["wyżej = lepiej", "niżej = lepiej"]),
            "Założenie": st.column_config.TextColumn(width="large"),
        })

    CELE = pd.DataFrame({
        "cel": [r["Cel"] / 100 if KPI[r["id"]]["rodzaj"] == "pct" else r["Cel"] for _, r in edyt.iterrows()],
        "kierunek": ["max" if r["Kierunek"] == "wyżej = lepiej" else "min" for _, r in edyt.iterrows()],
    }, index=edyt["id"])

    WYNIKI = zestaw_wynikow(M_F, SEK_F, CELE, MIN_F / CZAS_MECZU)
    OKNA_W = wyniki_okien(M, OKNA_F, CELE, CZAS_MECZU)

    st.subheader("Porównanie z celem (wybrany zakres)")
    tab = WYNIKI.copy()
    tab["Wartość"] = [fmt(v, i) for v, i in zip(tab["wartosc"], tab["id"])]
    tab["Cel"] = [("≥ " if kk == "max" else "≤ ") + fmt(c, i) for c, i, kk in zip(tab["cel"], tab["id"], tab["kierunek"])]
    tab["Realizacja"] = tab["realizacja"] * 100
    st.dataframe(
        tab[["id", "KPI", "grupa", "Wartość", "Cel", "Realizacja", "status"]], hide_index=True, width="stretch",
        column_config={"Realizacja": st.column_config.ProgressColumn(format="%.0f%%", min_value=0, max_value=150),
                       "status": "Status", "grupa": "Grupa"})
    st.caption("Realizacja = wartość / cel (dla „niżej = lepiej”: cel / wartość). "
               "✅ ≥ 100% · ⚠️ 90–99% · ❌ < 90%.")

# ----------------------------------------------------------------------------
# 1. DANE I MODEL
# ----------------------------------------------------------------------------
with zakl[0]:
    st.subheader("Import i przygotowanie danych")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Rekordy w tabeli faktów", len(M))
    c2.metric("Okienka czasowe", len(OKNA))
    c3.metric("Typy zdarzeń", len(TYPY))
    c4.metric("Strefy boiska", len(STREFY))

    lewa, prawa = st.columns([1, 1])
    with lewa:
        st.markdown("**Model danych (schemat gwiazdy)**")
        st.graphviz_chart("""
        digraph {
          rankdir=LR; node [shape=box, style="rounded,filled", fontname="Helvetica", fontsize=11];
          F [label="Zdarzenia_meczu\\n(fakty)", fillcolor="#1f4e9c", fontcolor="white"];
          O [label="Okienka_czasowe", fillcolor="#dce6f5"];
          T [label="Typy_zdarzen", fillcolor="#dce6f5"];
          S [label="Strefy", fillcolor="#dce6f5"];
          C [label="Cele_KPI\\n(referencyjna)", fillcolor="#fff3cd"];
          O -> F [label="id_okna  1:*"]; T -> F [label="id_typu  1:*"]; S -> F [label="id_strefy  1:*"];
          C -> F [style=dashed, label="miary statusu"];
        }""")
        st.markdown("**Rozpoznane arkusze**")
        st.dataframe(pd.DataFrame({"Tabela": [NAZWY_TABEL[k] for k in zrodla], "Arkusz w pliku": list(zrodla.values())}),
                     hide_index=True, width="stretch")
    with prawa:
        st.markdown("**Kontrola jakości danych**")
        st.dataframe(pd.DataFrame([{"Kontrola": n, "Wynik": w, "Status": "✅" if ok else "⚠️"} for n, w, ok in KONTROLE]),
                     hide_index=True, width="stretch")
        st.markdown("**Zgodność z sumami kontrolnymi z pliku**")
        caly = zestaw_wynikow(M, OKNA["sekundy_meczu"].sum(), CELE, 1.0).set_index("id")["wartosc"]
        st.dataframe(pd.DataFrame([
            {"Miara": "Podania (typ Podanie)", "Wartość": f"{suma(M, 'T01'):.0f}"},
            {"Miara": "Skuteczność podań", "Wartość": fmt(caly["C01"], "C01")},
            {"Miara": "Strzały", "Wartość": f"{caly['D04']:.0f}"},
            {"Miara": "xG", "Wartość": f"{caly['D03']:.2f}"},
            {"Miara": "Posiadanie piłki", "Wartość": fmt(caly["C04"], "C04")},
        ]), hide_index=True, width="stretch")
        if "Zgodność danych" in MECZ["opis"]:
            st.caption("Opis w pliku: " + MECZ["opis"]["Zgodność danych"])

    st.markdown("**Kroki przygotowania:** przycięcie spacji w tekstach → konwersja kolumn liczbowych → usunięcie "
                "duplikatów → kontrola kluczy obcych → odczyt zakresu minut z `okno_czasowe` i kontrola minut zdarzeń "
                "→ połączenie faktów z wymiarami → kolumna `wynik` (Udane / Nieudane / —) z kolumny `rezultat`.")
    with st.expander("Podgląd tabel"):
        wybor = st.selectbox("Tabela", ["Model płaski (fakty + wymiary)"] + [NAZWY_TABEL[k] for k in zrodla])
        if wybor.startswith("Model"):
            st.dataframe(M, hide_index=True, width="stretch")
        else:
            klucz = [k for k, v in NAZWY_TABEL.items() if v == wybor][0]
            st.dataframe(tabele[klucz], hide_index=True, width="stretch")

# ----------------------------------------------------------------------------
# 2. KPI
# ----------------------------------------------------------------------------
with zakl[1]:
    st.subheader(f"Kluczowe wskaźniki – {polowa.lower()}, {MIN_F:.0f} min")
    zrealizowane = (WYNIKI["status"] == "✅ Zrealizowany").sum()
    st.markdown(f"Zrealizowane cele: **{zrealizowane} / {len(WYNIKI)}** · "
                f"blisko celu: **{(WYNIKI['status'] == '⚠️ Blisko celu').sum()}** · "
                f"poniżej celu: **{(WYNIKI['status'] == '❌ Poniżej celu').sum()}**")

    for grupa in ["Model gry", "Cele własne"]:
        st.markdown(f"#### {grupa}")
        w = WYNIKI[WYNIKI["grupa"] == grupa].reset_index(drop=True)
        for start in range(0, len(w), 5):
            kolumny = st.columns(5)
            for kol, (_, r) in zip(kolumny, w.iloc[start:start + 5].iterrows()):
                if pd.isna(r["wartosc"]):
                    kol.metric(r["KPI"], "–", "brak zdarzeń", delta_color="off")
                    continue
                roznica = r["wartosc"] - r["cel"]
                delta = (f"{roznica * 100:+.1f} p.p. vs cel" if KPI[r["id"]]["rodzaj"] == "pct"
                         else f"{roznica:+.{KPI[r['id']].get('dec', 0)}f} vs cel")
                kol.metric(r["KPI"], fmt(r["wartosc"], r["id"]), delta,
                           delta_color="normal" if r["kierunek"] == "max" else "inverse",
                           help=f"{KPI[r['id']]['opis']} Cel: {fmt(r['cel'], r['id'])}. {r['status']}")

    st.markdown("#### Realizacja celów")
    wykres = WYNIKI.dropna(subset=["realizacja"]).copy()
    wykres["realizacja_proc"] = wykres["realizacja"].clip(upper=1.5) * 100
    wykres["etykieta"] = wykres["id"] + " " + wykres["KPI"]
    wykres["wartosc_txt"] = [fmt(v, i) for v, i in zip(wykres["wartosc"], wykres["id"])]
    wykres["cel_txt"] = [fmt(v, i) for v, i in zip(wykres["cel"], wykres["id"])]
    slupki = alt.Chart(wykres).mark_bar().encode(
        y=alt.Y("etykieta:N", sort=None, title=None, axis=alt.Axis(labelLimit=320)),
        x=alt.X("realizacja_proc:Q", title="Realizacja celu [%]", scale=alt.Scale(domain=[0, 150])),
        color=alt.Color("status:N", scale=alt.Scale(domain=list(KOLOR_STATUSU), range=list(KOLOR_STATUSU.values())),
                        legend=alt.Legend(orient="bottom", title=None)),
        tooltip=[alt.Tooltip("KPI:N"), alt.Tooltip("wartosc_txt:N", title="Wartość"),
                 alt.Tooltip("cel_txt:N", title="Cel"), alt.Tooltip("realizacja_proc:Q", title="Realizacja %", format=".0f")])
    linia = alt.Chart(pd.DataFrame({"x": [100]})).mark_rule(strokeDash=[4, 4], color="black").encode(x="x:Q")
    st.altair_chart((slupki + linia).properties(height=34 * len(wykres)), width="stretch")

    with st.expander("🧮 Definicje KPI i miary DAX (odpowiedniki obliczeń z aplikacji)"):
        st.markdown("W aplikacji KPI liczone są w pandas tak samo, jak robiłyby to miary DAX w modelu Power BI "
                    "– filtry z panelu bocznego działają jak kontekst filtra (okienka / połowa).")
        for k in KPI_DEF:
            st.markdown(f"**{k['id']} · {k['nazwa']}** – {k['opis']}")
            st.code(k["dax"], language="sql")
        st.markdown("**Miary statusu (przykład dla C01)**")
        st.code('Cel C01 = LOOKUPVALUE(Cele_KPI[wartosc_docelowa], Cele_KPI[id_celu], "C01")\n\n'
                "Realizacja C01 = DIVIDE([Skuteczność podań %], [Cel C01])\n\n"
                "Status C01 =\nSWITCH(TRUE(),\n    [Realizacja C01] >= 1,   \"✅ Zrealizowany\",\n"
                "    [Realizacja C01] >= 0.9, \"⚠️ Blisko celu\",\n    \"❌ Poniżej celu\")\n\n"
                "-- dla wskaźników sumowalnych cel w okienku skalowany do długości okna:\n"
                "Cel xG (okno) = [Cel xG] * DIVIDE(SUM(Okienka_czasowe[czas_trwania_min]), 90)", language="sql")

# ----------------------------------------------------------------------------
# 4. DYNAMIKA W OKIENKACH CZASOWYCH
# ----------------------------------------------------------------------------
KOLEJNOSC_OKIEN = OKNA_F["etykieta"].tolist()

with zakl[3]:
    st.subheader("Dynamika wskaźników w okienkach czasowych")
    st.dataframe(OKNA_F[["etykieta", "polowa", "czas_trwania_min", "faza_gry"]].rename(
        columns={"etykieta": "Okienko", "polowa": "Połowa", "czas_trwania_min": "Minuty", "faza_gry": "Faza gry"}),
        hide_index=True, width="stretch")

    st.markdown("#### Mapa realizacji celów (KPI × okienko)")
    mapa = OKNA_W.copy()
    mapa["etykieta"] = mapa["id"] + " " + mapa["KPI"]
    mapa["real_proc"] = (mapa["realizacja"].clip(upper=1.5) * 100).round(0)
    mapa["wartosc_txt"] = [fmt(v, i) for v, i in zip(mapa["wartosc"], mapa["id"])]
    mapa["cel_txt"] = [fmt(v, i) for v, i in zip(mapa["cel"], mapa["id"])]
    baza_mapy = alt.Chart(mapa).encode(
        x=alt.X("okno:N", sort=KOLEJNOSC_OKIEN, title=None, axis=alt.Axis(labelAngle=0, orient="top", labelOverlap=False)),
        y=alt.Y("etykieta:N", sort=[k["id"] + " " + k["nazwa"] for k in KPI_DEF], title=None,
                axis=alt.Axis(labelLimit=320)))
    kafle = baza_mapy.mark_rect(stroke="white").encode(
        color=alt.Color("real_proc:Q", title="Realizacja %",
                        scale=alt.Scale(domain=[50, 100, 150], range=["#c62828", "#fff59d", "#2e7d32"], clamp=True)),
        tooltip=["okno:N", "faza_gry:N", "KPI:N", alt.Tooltip("wartosc_txt:N", title="Wartość"),
                 alt.Tooltip("cel_txt:N", title="Cel w okienku"), alt.Tooltip("real_proc:Q", title="Realizacja %"),
                 "status:N"])
    teksty = baza_mapy.mark_text(fontSize=11).encode(text="wartosc_txt:N")
    st.altair_chart((kafle + teksty).properties(height=30 * len(KPI_DEF)), width="stretch")
    st.caption("W komórkach – wartość wskaźnika w okienku. Kolor – realizacja celu (cele sumowalne przeskalowane do długości "
               "okienka). Szare/puste pole = brak zdarzeń danego typu w okienku.")

    st.markdown("#### Wybrany wskaźnik w czasie")
    wybrany = st.selectbox("Wskaźnik", [k["id"] + " · " + k["nazwa"] for k in KPI_DEF], index=0)
    kid = wybrany.split(" · ")[0]
    seria = OKNA_W[OKNA_W["id"] == kid].copy()
    seria["wartosc_txt"] = [fmt(v, kid) for v in seria["wartosc"]]
    seria["cel_txt"] = [fmt(v, kid) for v in seria["cel"]]
    seria["y_txt"] = seria[["wartosc", "cel"]].max(axis=1)
    skala_y = alt.Axis(format=".0%") if KPI[kid]["rodzaj"] == "pct" else alt.Axis()
    b = alt.Chart(seria).encode(x=alt.X("okno:N", sort=KOLEJNOSC_OKIEN, title=None, axis=alt.Axis(labelAngle=0, labelOverlap=False)))
    sl = b.mark_bar(size=48).encode(
        y=alt.Y("wartosc:Q", title=KPI[kid]["nazwa"], axis=skala_y),
        color=alt.Color("status:N", scale=alt.Scale(domain=list(KOLOR_STATUSU) + ["— brak danych"],
                                                    range=list(KOLOR_STATUSU.values()) + ["#bdbdbd"]),
                        legend=alt.Legend(orient="bottom", title=None)),
        tooltip=["okno:N", "faza_gry:N", alt.Tooltip("wartosc_txt:N", title="Wartość"),
                 alt.Tooltip("cel_txt:N", title="Cel"), "status:N"])
    cel_tick = b.mark_tick(color="black", thickness=3, size=60).encode(y="cel:Q")
    etyk = b.mark_text(dy=-10, fontWeight="bold").encode(y="y_txt:Q", text="wartosc_txt:N")
    st.altair_chart((sl + cel_tick + etyk).properties(height=320), width="stretch")
    st.caption("Czarna kreska = cel w okienku. " + ("Cel sumowalny – przeskalowany do długości okienka."
                                                   if KPI[kid]["rodzaj"] == "count" else ""))

    lewa, prawa = st.columns(2)
    with lewa:
        st.markdown("#### Posiadanie i skuteczność podań")
        pp = OKNA_W[OKNA_W["id"].isin(["C01", "C04"])].copy()
        pp["Wskaźnik"] = pp["KPI"]
        cele_lin = pd.DataFrame({"Wskaźnik": [KPI["C01"]["nazwa"], KPI["C04"]["nazwa"]],
                                 "cel": [CELE.loc["C01", "cel"], CELE.loc["C04", "cel"]]})
        lin = alt.Chart(pp).mark_line(point=True).encode(
            x=alt.X("okno:N", sort=KOLEJNOSC_OKIEN, title=None, axis=alt.Axis(labelAngle=-30, labelOverlap=False)),
            y=alt.Y("wartosc:Q", axis=alt.Axis(format=".0%"), title=None, scale=alt.Scale(domain=[0, 1])),
            color=alt.Color("Wskaźnik:N", scale=alt.Scale(range=[NIEBIESKI, ZOLTY]), legend=alt.Legend(orient="bottom")),
            tooltip=["okno:N", "faza_gry:N", "Wskaźnik:N", alt.Tooltip("wartosc:Q", format=".1%")])
        cl = alt.Chart(cele_lin).mark_rule(strokeDash=[5, 4]).encode(
            y="cel:Q", color=alt.Color("Wskaźnik:N", scale=alt.Scale(range=[NIEBIESKI, ZOLTY]), legend=None))
        st.altair_chart((lin + cl).properties(height=300), width="stretch")
        st.caption("Linie przerywane – cele.")
    with prawa:
        st.markdown("#### Bilans zagrożenia: xG vs xGOT rywala")
        bil = (M[M["id_okna"].isin(OKNA_F["id_okna"])].groupby("id_okna")[["xG", "xGOT_przeciw"]].sum()
               .reindex(OKNA_F["id_okna"]).fillna(0).reset_index().merge(OKNA_F[["id_okna", "etykieta"]], on="id_okna"))
        bil = bil.melt(id_vars=["id_okna", "etykieta"], value_vars=["xG", "xGOT_przeciw"], var_name="miara", value_name="wartosc")
        bil["miara"] = bil["miara"].map({"xG": "xG (my)", "xGOT_przeciw": "xGOT rywala"})
        st.altair_chart(alt.Chart(bil).mark_bar().encode(
            x=alt.X("etykieta:N", sort=KOLEJNOSC_OKIEN, title=None, axis=alt.Axis(labelAngle=-30, labelOverlap=False)),
            xOffset="miara:N", y=alt.Y("wartosc:Q", title=None),
            color=alt.Color("miara:N", scale=alt.Scale(range=[NIEBIESKI, "#c62828"]), legend=alt.Legend(orient="bottom", title=None)),
            tooltip=["etykieta:N", "miara:N", alt.Tooltip("wartosc:Q", format=".2f")]).properties(height=300),
            width="stretch")
        st.caption("Przewaga czerwonych słupków = okres, w którym rywal stwarzał groźniejsze sytuacje.")

# ----------------------------------------------------------------------------
# 5. STREFY I ZDARZENIA
# ----------------------------------------------------------------------------
with zakl[4]:
    st.subheader("Strefy boiska i zdarzenia")
    lewa, prawa = st.columns(2)
    with lewa:
        st.markdown("#### Podania wg typu i strefy")
        pod = M_F[(M_F["kategoria"] == "Podania") & (M_F["wynik"] != "—")]
        pod = (pod.assign(celne=np.where(pod["wynik"] == "Udane", pod["liczba"], 0))
               .groupby(["typ_zdarzenia", "id_strefy", "strefa"], as_index=False)[["celne", "liczba"]].sum())
        pod["celnosc"] = pod["celne"] / pod["liczba"]
        pod["opis"] = (pod["celne"].astype(int).astype(str) + "/" + pod["liczba"].astype(int).astype(str)
                       + " · " + (pod["celnosc"] * 100).round(0).astype(int).astype(str) + "%")
        baza_p = alt.Chart(pod).encode(
            x=alt.X("id_strefy:N", sort=STREFY["id_strefy"].tolist(), title=None,
                    axis=alt.Axis(labelAngle=0, orient="top")),
            y=alt.Y("typ_zdarzenia:N", title=None, axis=alt.Axis(labelLimit=250)))
        st.altair_chart((baza_p.mark_rect(stroke="white").encode(
            color=alt.Color("celnosc:Q", title="Celność", legend=alt.Legend(format=".0%", orient="bottom"),
                            scale=alt.Scale(domain=[0.3, 0.75, 0.9], range=["#c62828", "#fff59d", "#2e7d32"], clamp=True)),
            tooltip=["typ_zdarzenia:N", "strefa:N", alt.Tooltip("celne:Q", title="Celne"),
                     alt.Tooltip("liczba:Q", title="Wszystkie"), alt.Tooltip("celnosc:Q", format=".1%", title="Celność")])
            + baza_p.mark_text(fontSize=12).encode(text="opis:N")).properties(height=260), width="stretch")
        st.caption("Celne / wszystkie oraz celność podań w danej strefie. Puste pole = brak podań tego typu w strefie. "
                   + " · ".join(f"**{i}** = {s}" for i, s in zip(STREFY["id_strefy"], STREFY["strefa"])))
    with prawa:
        st.markdown("#### Gdzie bronimy? Akcje obronne wg strefy")
        obr = M[M["id_okna"].isin(OKNA_F["id_okna"]) & (M["kategoria"] == "Obrona")]
        obr = obr.groupby(["etykieta", "strefa"], as_index=False)["liczba"].sum()
        st.altair_chart(alt.Chart(obr).mark_bar().encode(
            x=alt.X("etykieta:N", sort=KOLEJNOSC_OKIEN, title=None, axis=alt.Axis(labelAngle=-30, labelOverlap=False)),
            y=alt.Y("liczba:Q", stack="normalize", title="Udział akcji obronnych", axis=alt.Axis(format=".0%")),
            color=alt.Color("strefa:N", scale=alt.Scale(scheme="blues", reverse=True),
                            legend=alt.Legend(orient="bottom", title=None, columns=1, labelLimit=400)),
            tooltip=["etykieta:N", "strefa:N", "liczba:Q"]).properties(height=330), width="stretch")
        st.caption("Akcje obronne: próby odbioru, wygrane pojedynki, wybicia, przechwyty, faule, błędy. "
                   "Duży udział strefy obrony = niski blok / cofnięcie się drużyny.")

    st.markdown("#### Eksplorator zdarzeń")
    k1, k2 = st.columns(2)
    kat = k1.multiselect("Kategoria", sorted(M_F["kategoria"].unique()), default=sorted(M_F["kategoria"].unique()))
    stref = k2.multiselect("Strefa", STREFY["strefa"].tolist(), default=STREFY["strefa"].tolist())
    ex = M_F[M_F["kategoria"].isin(kat) & M_F["strefa"].isin(stref)]
    piv = ex.pivot_table(index=["kategoria", "typ_zdarzenia"], columns="etykieta", values="liczba", aggfunc="sum",
                         fill_value=0)
    piv = piv.reindex(columns=[c for c in KOLEJNOSC_OKIEN if c in piv.columns])
    piv["Razem"] = piv.sum(axis=1)
    st.dataframe(piv, width="stretch")
    strzaly = M_F[M_F["id_typu"] == "T05"][["etykieta", "minuta", "strefa", "rezultat", "xG", "xGOT"]]
    st.markdown("**Strzały**")
    st.dataframe(strzaly.rename(columns={"etykieta": "Okienko"}), hide_index=True, width="stretch")

# ----------------------------------------------------------------------------
# 6. WNIOSKI I REKOMENDACJE
# ----------------------------------------------------------------------------
def generuj_wnioski():
    w = WYNIKI.dropna(subset=["realizacja"])
    linie = {"podsumowanie": [], "mocne": [], "slabe": [], "dynamika": [], "rekomendacje": []}
    zr = (w["status"] == "✅ Zrealizowany").sum()
    linie["podsumowanie"].append(
        f"W analizowanym zakresie ({polowa.lower()}, {MIN_F:.0f} min) zrealizowano **{zr} z {len(w)}** celów KPI; "
        f"w modelu gry (C01–C05): **{(w[w['grupa'] == 'Model gry']['status'] == '✅ Zrealizowany').sum()} z "
        f"{(w['grupa'] == 'Model gry').sum()}**.")

    for _, r in w[w["status"] == "✅ Zrealizowany"].sort_values("realizacja", ascending=False).iterrows():
        linie["mocne"].append(f"**{r['KPI']}**: {fmt(r['wartosc'], r['id'])} (cel {fmt(r['cel'], r['id'])}, "
                              f"realizacja {min(r['realizacja'], 1.5):.0%}).")
    slabe = w[w["status"] != "✅ Zrealizowany"].sort_values("realizacja")
    for _, r in slabe.iterrows():
        linie["slabe"].append(f"{r['status'][:2]} **{r['KPI']}**: {fmt(r['wartosc'], r['id'])} wobec celu "
                              f"{fmt(r['cel'], r['id'])} ({r['realizacja']:.0%}).")

    # Dynamika: indeks okna = mediana realizacji wszystkich KPI w okienku
    ow = OKNA_W.dropna(subset=["realizacja"]).copy()
    ow["r"] = ow["realizacja"].clip(upper=1.5)
    indeks = ow.groupby(["okno", "faza_gry"], sort=False)["r"].median().reset_index()
    if len(indeks) > 1:
        naj, najg = indeks.loc[indeks["r"].idxmax()], indeks.loc[indeks["r"].idxmin()]
        linie["dynamika"].append(f"Najlepszy okres: **{naj['okno']}** – „{naj['faza_gry']}” "
                                 f"(mediana realizacji celów {'≥150%' if naj['r'] >= 1.5 else f'{naj['r']:.0%}'}).")
        linie["dynamika"].append(f"Najsłabszy okres: **{najg['okno']}** – „{najg['faza_gry']}” "
                                 f"(mediana realizacji celów {najg['r']:.0%}).")
    for kid in ["C01", "C04"]:
        s = OKNA_W[OKNA_W["id"] == kid].dropna(subset=["wartosc"])
        if len(s) > 1:
            lo, hi = s.loc[s["wartosc"].idxmin()], s.loc[s["wartosc"].idxmax()]
            linie["dynamika"].append(f"{KPI[kid]['nazwa']}: od {fmt(lo['wartosc'], kid)} ({lo['okno']}) "
                                     f"do {fmt(hi['wartosc'], kid)} ({hi['okno']}).")
    if polowa == "Cały mecz" and OKNA_F["polowa"].nunique() == 2:
        pol = []
        for p in sorted(OKNA_F["polowa"].unique()):
            op = OKNA_F[OKNA_F["polowa"] == p]
            dp = M[M["id_okna"].isin(op["id_okna"])]
            v = oblicz_kpi(dp, op["sekundy_meczu"].sum())
            pol.append((p, v))
        (p1, v1), (p2, v2) = pol
        linie["dynamika"].append(
            f"Porównanie połów ({p1[:2]} → {p2[:2]}): skuteczność podań {fmt(v1['C01'], 'C01')} → {fmt(v2['C01'], 'C01')}, "
            f"posiadanie {fmt(v1['C04'], 'C04')} → {fmt(v2['C04'], 'C04')}, xG {v1['D03']:.2f} → {v2['D03']:.2f}, "
            f"xGOT rywala {v1['D07']:.2f} → {v2['D07']:.2f}, wybicia {v1['D09']:.0f} → {v2['D09']:.0f}.")
    obr = M[M["id_okna"].isin(OKNA_F["id_okna"]) & (M["kategoria"] == "Obrona")]
    if not obr.empty:
        udz = (obr.assign(s1=obr["id_strefy"] == "S1").groupby("etykieta", sort=False)
               .apply(lambda g: g.loc[g["s1"], "liczba"].sum() / g["liczba"].sum(), include_groups=False))
        glebokie = udz[udz >= 0.99].index.tolist()
        if glebokie:
            linie["dynamika"].append("Wszystkie akcje obronne we własnej tercji w okienkach: **"
                                     + ", ".join(glebokie) + "** – drużyna broniła się bardzo nisko.")

    for _, r in slabe.iterrows():
        linie["rekomendacje"].append(f"**{r['KPI']}** – {REKOMENDACJE[r['id']]}")
    if len(indeks) > 1:
        linie["rekomendacje"].append(
            f"**Zarządzanie okresami słabości ({najg['okno']})** – przygotować plan na tę fazę: wcześniejsze zmiany, "
            "jasny sygnał do wyższego ustawienia bloku i utrzymywania piłki zamiast samych wybić.")
    return linie


with zakl[5]:
    st.subheader("Wnioski i rekomendacje dla sztabu")
    st.caption("Wnioski generowane automatycznie z danych – zmieniają się razem z filtrami i celami.")
    W = generuj_wnioski()
    for x in W["podsumowanie"]:
        st.markdown(x)
    lewa, prawa = st.columns(2)
    with lewa:
        st.markdown("#### 💪 Mocne strony (cele zrealizowane)")
        st.markdown("\n".join(f"- {x}" for x in W["mocne"]) or "_brak_")
    with prawa:
        st.markdown("#### 🔧 Obszary wymagające poprawy")
        st.markdown("\n".join(f"- {x}" for x in W["slabe"]) or "_brak – wszystkie cele zrealizowane_")
    st.markdown("#### ⏱️ Dynamika meczu")
    st.markdown("\n".join(f"- {x}" for x in W["dynamika"]) or "_wybierz więcej niż jedno okienko_")
    st.markdown("#### 🎯 Rekomendacje treningowe i taktyczne")
    st.markdown("\n".join(f"{i}. {x}" for i, x in enumerate(W["rekomendacje"], 1)) or "_brak_")

    st.markdown("#### 🗒️ Notatki sztabu")
    notatki = st.text_area("Dodatkowe obserwacje (trafią do raportu)", height=120,
                           placeholder="np. obserwacje z wideo, sytuacja kadrowa, plan na kolejny mikrocykl…")

    raport = [f"# Raport KPI – {MECZ['druzyny']} {MECZ['wynik']}",
              f"{MECZ['rozgrywki']} · {MECZ['data']} · zakres: {polowa}, {MIN_F:.0f} min · wygenerowano {date.today()}", "",
              "## KPI vs cel", "| KPI | Wartość | Cel | Realizacja | Status |", "|---|---|---|---|---|"]
    for _, r in WYNIKI.iterrows():
        raport.append(f"| {r['id']} {r['KPI']} | {fmt(r['wartosc'], r['id'])} | "
                      f"{'≥' if r['kierunek'] == 'max' else '≤'} {fmt(r['cel'], r['id'])} | "
                      f"{'' if pd.isna(r['realizacja']) else f'{r['realizacja']:.0%}'} | {r['status']} |")
    for tytul, klucz in [("Podsumowanie", "podsumowanie"), ("Mocne strony", "mocne"), ("Obszary do poprawy", "slabe"),
                         ("Dynamika meczu", "dynamika"), ("Rekomendacje", "rekomendacje")]:
        raport += ["", f"## {tytul}"] + [f"- {x}" for x in W[klucz]]
    if notatki.strip():
        raport += ["", "## Notatki sztabu", notatki.strip()]
    tekst = "\n".join(raport)

    k1, k2 = st.columns(2)
    k1.download_button("⬇️ Pobierz raport (Markdown)", tekst, file_name="raport_kpi_meczu.md", mime="text/markdown")
    eksport = OKNA_W[["id_okna", "okno", "faza_gry", "id", "KPI", "wartosc", "cel", "realizacja", "status"]]
    k2.download_button("⬇️ Pobierz KPI w okienkach (CSV)", eksport.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                       file_name="kpi_okienka.csv", mime="text/csv")
