# generator-prezentacji
"""
Generator prezentacji raportowej (wersja v2 — oparta o zewnętrzny szablon.pptx)
-------------------------------------------------------------------------------
Skrypt wczytuje firmowy plik `szablon.pptx` (z tłem, układem graficznym, logo i fontami
zapisanymi we Wzorcu slajdów), oczyszcza ewentualne slajdy przykładowe z szablonu,
wczytuje dane z `dane_raportowe.xlsx`, generuje wykresy z przezroczystym tłem
i zapisuje gotowy raport (`Raport_Status_BOP.pptx`).

Krok 1 — sprawdzenie układów (layouts) w Twoim pliku szablon.pptx:
    python generuj_raport-v2.py --sprawdz-szablon

Krok 2 — wygenerowanie prezentacji:
    python generuj_raport-v2.py

Wymagane biblioteki:
    python -m pip install python-pptx pandas openpyxl matplotlib numpy
"""

import os
import sys
import tempfile
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement


# =============================================================================
# KONFIGURACJA PLIKÓW I UKŁADÓW SZABLONU (DOPASUJ POD SWÓJ szablon.pptx)
# =============================================================================
PLIK_SZABLONU = "szablon.pptx"          # Oczyszczony szablon firmowy (wzorzec slajdów)
PLIK_DANYCH = "dane_raportowe.xlsx"     # Ustandaryzowany plik pośredni z danymi
PLIK_WYJSCIOWY = "Raport_Status_BOP.pptx"

# Indeksy układów (Slide Layouts) z Twojego pliku szablon.pptx.
# Uruchom: `python generuj_raport-v2.py --sprawdz-szablon`, żeby zobaczyć dokładne numery!
UKLAD_OKLADKA = 0   # Zwykle: Slajd tytułowy (okładka z grafiką i logo)
UKLAD_TRESC = 5     # Zwykle: "Tylko tytuł" lub "Pusty" z tłem i logo w prawym górnym rogu

# Czy przed generowaniem usunąć slajdy, które zostały w pliku szablon.pptx?
# True = możesz zostawić przykładowe slajdy w szablonie, a skrypt i tak zbuduje raport na czysto.
USUN_ISTNIEJACE_SLAJDY_Z_SZABLONU = True

# Czy usuwać puste, niewypełnione symbole zastępcze ("Kliknij, aby dodać tekst") ze slajdów?
USUN_PUSTE_PLACEHOLDERY = True

# Czy wpisywać tytuł do natywnego pola tytułu z szablonu (zachowuje font i pozycję ze wzorca)?
UZYJ_NATYWNEGO_TYTULU = True

# Ustaw True tylko wtedy, gdy Twój szablon.pptx NIE ma numeracji slajdów we wzorcu.
DODAJ_RECZNIE_NUMER_SLAJDU = False

# Paleta barw dla tabel i wykresów (wykresy mają przezroczyste tło, więc stapiają się z szablonem)
KOLOR_GRANAT = RGBColor(0x00, 0x2D, 0x5A)
KOLOR_GRANAT_CIEMNY = RGBColor(0x08, 0x1D, 0x3D)
KOLOR_MORSKI = RGBColor(0x16, 0x6B, 0x93)
KOLOR_NIEBIESKI_JASNY = RGBColor(0xD8, 0xE6, 0xF3)
KOLOR_SZARY_TEKST = RGBColor(0x22, 0x22, 0x22)
KOLOR_SZARY_ZEBRA = RGBColor(0xED, 0xF1, 0xF5)
KOLOR_BIALY = RGBColor(0xFF, 0xFF, 0xFF)
KOLOR_ZOLTY_SUMA = RGBColor(0xC9, 0xB0, 0x1C)

FONT_GLOWNY = "Calibri"


# =============================================================================
# NARZĘDZIA OBSŁUGI SZABLONU .PPTX
# =============================================================================
def sprawdz_szablon(sciezka_szablonu):
    """Wypisuje w terminalu wszystkie układy (Slide Layouts) i ich placeholdery."""
    if not os.path.exists(sciezka_szablonu):
        print(f"Nie znaleziono pliku szablonu: {sciezka_szablonu}")
        print("Zapisz swój oczyszczony plik PowerPoint jako 'szablon.pptx' w tym folderze.")
        return

    prs = Presentation(sciezka_szablonu)
    print(f"=== DIAGNOSTYKA SZABLONU: {sciezka_szablonu} ===")
    print(f"Wymiary slajdu: {prs.slide_width.inches:.3f}\" x {prs.slide_height.inches:.3f}\"")
    print(f"Liczba obecnych slajdów w szablonie: {len(prs.slides)}")
    print(f"Liczba układów (Slide Layouts): {len(prs.slide_layouts)}\n")

    for idx, layout in enumerate(prs.slide_layouts):
        print(f"  Layout [{idx:2d}]: {layout.name}")
        for ph in layout.placeholders:
            ph_type = ph.placeholder_format.type
            print(f"      - Placeholder idx={ph.placeholder_format.idx:2d} | typ={ph_type} | nazwa='{ph.name}'")
    print("\nWpisz wybrane numery do stałych UKLAD_OKLADKA oraz UKLAD_TRESC na górze skryptu.")


def usun_wszystkie_slajdy(prs):
    """Bezpiecznie usuwa wszystkie istniejące slajdy z szablonu, zachowując Wzorzec slajdów."""
    xml_slides = prs.slides._sldIdLst
    for sldId in list(xml_slides):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        xml_slides.remove(sldId)


def pobierz_uklad(prs, indeks):
    """Pobiera układ o podanym indeksie z bezpiecznym fallbackiem na ostatni/pierwszy układ."""
    if 0 <= indeks < len(prs.slide_layouts):
        return prs.slide_layouts[indeks]
    print(f"[UWAGA] Brak układu o indeksie {indeks} w szablonie (dostępne: 0..{len(prs.slide_layouts)-1}). Używam układu 0.")
    return prs.slide_layouts[0]


def wyczysc_puste_placeholdery(slide, pomijaj_idx=None):
    """Usuwa nieużyte pola tekstowe ze wzorca ('Kliknij, aby dodać...'), by nie zaśmiecały slajdu."""
    if not USUN_PUSTE_PLACEHOLDERY:
        return
    pomijaj = set(pomijaj_idx or [])
    for ph in list(slide.placeholders):
        if ph.placeholder_format.idx in pomijaj:
            continue
        if ph.has_text_frame and not ph.text_frame.text.strip():
            sp = ph._element
            sp.getparent().remove(sp)


def inicjalizuj_slajd_tresc(prs, tytul, nr_slajdu, podtytul=None):
    """
    Dodaje nowy slajd na bazie układu UKLAD_TRESC z szablonu.pptx.
    Tło, paski graficzne i logo pochodzą bezpośrednio ze Wzorca slajdów szablonu.
    """
    slide = prs.slides.add_slide(pobierz_uklad(prs, UKLAD_TRESC))
    uzyte_ph = set()

    # Tytuł: najpierw próbujemy natywnego placeholdera ze wzorca, inaczej pole tekstowe
    if UZYJ_NATYWNEGO_TYTULU and slide.shapes.title is not None:
        title_shape = slide.shapes.title
        title_shape.text = tytul
        uzyte_ph.add(title_shape.placeholder_format.idx)
    else:
        tb = slide.shapes.add_textbox(Inches(0.85), Inches(0.18), Inches(11.0), Inches(0.55))
        p = tb.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = tytul
        r.font.name = FONT_GLOWNY
        r.font.size = Pt(24)
        r.font.bold = True
        r.font.color.rgb = KOLOR_GRANAT_CIEMNY

    if podtytul:
        tb_sub = slide.shapes.add_textbox(Inches(0.85), Inches(0.72), Inches(11.0), Inches(0.35))
        p_sub = tb_sub.text_frame.paragraphs[0]
        p_sub.alignment = PP_ALIGN.CENTER
        r_sub = p_sub.add_run()
        r_sub.text = podtytul
        r_sub.font.name = FONT_GLOWNY
        r_sub.font.size = Pt(16)
        r_sub.font.bold = True
        r_sub.font.color.rgb = KOLOR_GRANAT

    if DODAJ_RECZNIE_NUMER_SLAJDU:
        nr_box = slide.shapes.add_textbox(Inches(12.35), Inches(7.08), Inches(0.70), Inches(0.30))
        p_nr = nr_box.text_frame.paragraphs[0]
        p_nr.alignment = PP_ALIGN.RIGHT
        r_nr = p_nr.add_run()
        r_nr.text = str(nr_slajdu)
        r_nr.font.name = FONT_GLOWNY
        r_nr.font.size = Pt(9)
        r_nr.font.color.rgb = RGBColor(0x55, 0x62, 0x70)

    wyczysc_puste_placeholdery(slide, pomijaj_idx=uzyte_ph)
    return slide


# =============================================================================
# FUNKCJE POMOCNICZE (XML / FORMATOWANIE TABEL / NOTATKI)
# =============================================================================
def ustaw_obramowanie_komorki(cell, kolor="8EA0B5", szerokosc="6350"):
    tcPr = cell._tc.get_or_add_tcPr()
    for krawedz in ("lnL", "lnR", "lnT", "lnB"):
        for stary in tcPr.findall(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{krawedz}"):
            tcPr.remove(stary)
        ln = OxmlElement(f"a:{krawedz}")
        ln.set("w", szerokosc)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solidFill = OxmlElement("a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", kolor)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)


def formatuj_komorke(
    cell,
    tekst,
    rozmiar=9,
    pogrubienie=False,
    kolor_tekstu=KOLOR_SZARY_TEKST,
    kolor_tla=None,
    wyrownanie=PP_ALIGN.CENTER,
    kolor_ramki="9AA8B8",
    margines_pion=0.02,
    margines_poz=0.04,
):
    cell.text = ""
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_top = Inches(margines_pion)
    cell.margin_bottom = Inches(margines_pion)
    cell.margin_left = Inches(margines_poz)
    cell.margin_right = Inches(margines_poz)

    if kolor_tla is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = kolor_tla

    p = cell.text_frame.paragraphs[0]
    p.alignment = wyrownanie
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    run = p.add_run()
    run.text = str(tekst)
    run.font.name = FONT_GLOWNY
    run.font.size = Pt(rozmiar)
    run.font.bold = pogrubienie
    run.font.color.rgb = kolor_tekstu

    ustaw_obramowanie_komorki(cell, kolor=kolor_ramki)


def kolor_heatmapy_nps(wartosc):
    if pd.isna(wartosc):
        return RGBColor(0xE5, 0xE7, 0xEB)
    if wartosc >= 75:
        return RGBColor(0x4E, 0x7A, 0x27)
    if wartosc >= 55:
        return RGBColor(0xA4, 0x98, 0x22)
    if wartosc >= 35:
        return RGBColor(0xC9, 0x7A, 0x2B)
    return RGBColor(0xB8, 0x44, 0x2A)


def format_pl(wartosc, miejsca=2, procent=False):
    if pd.isna(wartosc):
        return "-"
    s = f"{wartosc:.{miejsca}f}".replace(".", ",")
    return f"{s}%" if procent else s


def dodaj_notatki(slide, tekst):
    slide.notes_slide.notes_text_frame.text = tekst


# =============================================================================
# GENERATORY WYKRESÓW (MATPLOTLIB — PRZEZROCZYSTE TŁO)
# =============================================================================
def wykres_nps_tygodniowy(df, sciezka):
    fig, ax = plt.subplots(figsize=(11.6, 3.65), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    x = np.arange(len(df))
    etykiety = df["Tydzien"].tolist()

    ax.plot(x, df["NPS_CC"], color="#3B6E9C", lw=2.0, label="NPS CC")
    ax.plot(x, df["NPS_Procesy"], color="#9E4B20", lw=2.0, label="NPS procesy")
    ax.plot(x, df["Krytycy_Procesy_proc"], color="#C69214", lw=1.8, label="Krytycy v wszystkie ankiety NPS procesy")
    ax.plot(x, df["Krytycy_CC_proc"], color="#6E7885", lw=1.6, label="Krytycy v wszystkie ankiety NPS CC")

    z_cc = np.polyfit(x, df["NPS_CC"], 1)
    ax.plot(x, np.poly1d(z_cc)(x), color="#3B6E9C", ls=":", lw=1.2, label="Liniowa (NPS CC)")
    z_pr = np.polyfit(x, df["NPS_Procesy"], 1)
    ax.plot(x, np.poly1d(z_pr)(x), color="#9E4B20", ls=":", lw=1.2, label="Liniowa (NPS procesy)")

    for i in range(len(df)):
        if i % 2 == 0 or i >= len(df) - 3:
            ax.annotate(f"{df['NPS_CC'].iloc[i]:.1f}%".replace(".", ","), (x[i], df["NPS_CC"].iloc[i]),
                        textcoords="offset points", xytext=(0, 5), ha="center", fontsize=6.5, fontweight="bold", color="#1E3A5F")
            ax.annotate(f"{df['NPS_Procesy'].iloc[i]:.1f}%".replace(".", ","), (x[i], df["NPS_Procesy"].iloc[i]),
                        textcoords="offset points", xytext=(0, 5), ha="center", fontsize=6.5, fontweight="bold", color="#7A3614")
            ax.annotate(f"{df['Krytycy_Procesy_proc'].iloc[i]:.1f}%".replace(".", ","), (x[i], df["Krytycy_Procesy_proc"].iloc[i]),
                        textcoords="offset points", xytext=(0, 4), ha="center", fontsize=6.0, color="#6B500A")
            ax.annotate(f"{df['Krytycy_CC_proc'].iloc[i]:.1f}%".replace(".", ","), (x[i], df["Krytycy_CC_proc"].iloc[i]),
                        textcoords="offset points", xytext=(0, -8), ha="center", fontsize=6.0, color="#4A5568")

    ax.set_title("NPS CC i operacje", fontsize=11, color="#334155", pad=6)
    ax.set_ylim(0, 105)
    ax.set_yticks(range(0, 101, 10))
    ax.set_yticklabels([f"{v}%" for v in range(0, 101, 10)], fontsize=7.5, color="#475569")
    ax.set_xticks(x)
    ax.set_xticklabels(etykiety, rotation=42, ha="right", fontsize=7.2, color="#334155")
    ax.grid(axis="y", color="#CBD5E1", lw=0.6, alpha=0.8)
    for spine in ("top", "right", "left"):
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color("#94A3B8")

    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.25), ncol=3, frameon=False, fontsize=7.5)
    plt.tight_layout()
    plt.savefig(sciezka, dpi=220, transparent=True)
    plt.close(fig)


def wykres_nps_czat(df, sciezka):
    fig, ax = plt.subplots(figsize=(11.2, 5.1), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    x = np.arange(len(df))
    szer = 0.42
    p_vals = df["Promotor_proc"].values
    n_vals = df["Neutralny_proc"].values
    k_vals = df["Krytyk_proc"].values
    nps_vals = df["NPS"].values

    ax.bar(x, p_vals, width=szer, color="#7CAAD1", label="Promotor Udział")
    ax.bar(x, n_vals, width=szer, bottom=p_vals, color="#1C6EA4", label="Neutralny Udział")
    ax.bar(x, k_vals, width=szer, bottom=p_vals + n_vals, color="#B21818", label="Krytyk Udział")
    ax.plot(x, nps_vals, color="#163F6B", lw=2.3, marker="o", markersize=3.5, label="NPS")

    for i in range(len(df)):
        ax.text(x[i], p_vals[i] * 0.50, f"{int(p_vals[i])}%", ha="center", va="center", fontsize=7.5, color="#0F172A")
        ax.text(x[i], p_vals[i] + n_vals[i] / 2, f"{int(n_vals[i])}%", ha="center", va="center", fontsize=7.2, color="#FFFFFF")
        ax.text(x[i], p_vals[i] + n_vals[i] + k_vals[i] / 2, f"{int(k_vals[i])}%", ha="center", va="center", fontsize=7.2, color="#FFFFFF")
        ax.annotate(f"{int(nps_vals[i])}%", (x[i], nps_vals[i]), textcoords="offset points",
                    xytext=(12, -4), ha="left", fontsize=7.5, fontweight="bold", color="#0F2942")

    ax.set_ylim(0, 106)
    ax.set_yticks(range(0, 101, 10))
    ax.set_yticklabels([f"{v}%" for v in range(0, 101, 10)], fontsize=8, color="#334155")
    ax.set_xticks(x)
    ax.set_xticklabels(df["Miesiac"], rotation=42, ha="right", fontsize=8, color="#1E293B")
    ax.grid(axis="y", color="#CBD5E1", lw=0.6, alpha=0.8)
    for spine in ("top", "right", "left"):
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color("#94A3B8")

    ax.legend(loc="upper center", bbox_to_anchor=(0.45, -0.22), ncol=4, frameon=False, fontsize=8.5)
    plt.tight_layout()
    plt.savefig(sciezka, dpi=220, transparent=True)
    plt.close(fig)


def wykres_reklamacje_tyg(df, srednia_3q, sciezka):
    fig, ax = plt.subplots(figsize=(5.8, 2.55), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    x = np.arange(len(df))
    ax.bar(x, df["Liczba_reklamacji_POP"], width=0.38, color="#1F5E92", label="Liczba reklamacji")
    ax.axhline(srednia_3q, color="#B85D19", lw=2.0, label="Średnia liczba reklamacji 3Q")

    ax.set_title("Liczba reklamacji POP", fontsize=11, color="#334155", pad=6)
    ax.set_xticks(x)
    ax.set_xticklabels(df["Tydzien"].astype(str), fontsize=7.5, color="#334155")
    ax.set_ylim(0, max(df["Liczba_reklamacji_POP"].max(), srednia_3q) * 1.15)
    ax.tick_params(axis="y", labelsize=7.5, colors="#475569")
    ax.grid(axis="y", color="#CBD5E1", lw=0.6, alpha=0.8)
    for spine in ("top", "right", "left"):
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color("#94A3B8")

    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.15), ncol=2, frameon=False, fontsize=7.5)
    plt.tight_layout()
    plt.savefig(sciezka, dpi=220, transparent=True)
    plt.close(fig)


def wykres_reklamacje_biura(df, sciezka):
    fig, ax = plt.subplots(figsize=(5.6, 5.4), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    df_plot = df.iloc[::-1].reset_index(drop=True)
    y = np.arange(len(df_plot))
    h = 0.15
    kolory = [("#99BADD", "T52", "52"), ("#4E8AC7", "T51", "51"), ("#1E5AA8", "T50", "50"),
              ("#0B2A5B", "T49", "49"), ("#9B1C1C", "T48", "48")]

    for idx, (kol, col_name, lbl) in enumerate(kolory):
        offset = (2 - idx) * h
        ax.barh(y + offset, df_plot[col_name], height=h, color=kol, label=lbl)

    ax.set_title("Biura i tematyka", fontsize=11, color="#334155", pad=8)
    ax.set_yticks(y)
    ax.set_yticklabels(df_plot["Biuro_Tematyka"], fontsize=7.2, color="#1E293B")
    ax.tick_params(axis="x", labelsize=7.5, colors="#475569")
    ax.grid(axis="x", color="#CBD5E1", lw=0.6, alpha=0.8)
    for spine in ("top", "right", "bottom"):
        ax.spines[spine].set_visible(False)
    ax.spines["left"].set_color("#94A3B8")

    ax.legend(loc="upper center", bbox_to_anchor=(0.35, -0.07), ncol=5, frameon=False, fontsize=7.5)
    plt.tight_layout()
    plt.savefig(sciezka, dpi=220, transparent=True)
    plt.close(fig)


def wykres_top_tematy(df_agg, tytul_wykresu, sciezka):
    fig, ax = plt.subplots(figsize=(5.65, 5.25), dpi=220)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    y = np.arange(len(df_agg))
    h = 0.15
    serie = [
        ("T48", "48", "#A6C4E0"),
        ("T49", "49", "#4A86C5"),
        ("T50", "50", "#1E5AA8"),
        ("T51", "51", "#0B2552"),
        ("T52", "52", "#C8102E"),
    ]
    for idx, (col, lbl, kol) in enumerate(serie):
        offset = (2 - idx) * h
        ax.barh(y + offset, df_agg[col], height=h, color=kol, label=lbl)

    ax.set_title(tytul_wykresu, fontsize=11.5, color="#334155", pad=10)
    ax.set_yticks(y)
    ax.set_yticklabels(df_agg["Temat"], fontsize=8.0, color="#1E293B")
    ax.tick_params(axis="x", labelsize=8.0, colors="#475569")
    ax.grid(axis="x", color="#CBD5E1", lw=0.6, alpha=0.8)
    for spine in ("top", "right", "bottom"):
        ax.spines[spine].set_visible(False)
    ax.spines["left"].set_color("#94A3B8")

    ax.legend(title="tydzień", title_fontsize=7.8, loc="center left",
              bbox_to_anchor=(1.01, 0.5), frameon=False, fontsize=7.8)
    plt.tight_layout()
    plt.savefig(sciezka, dpi=220, transparent=True)
    plt.close(fig)


# =============================================================================
# BUDOWA POSZCZEGÓLNYCH SLAJDÓW (NA BAZIE szablon.pptx)
# =============================================================================
def zbuduj_slajd_1_okladka(prs, cfg):
    slide = prs.slides.add_slide(pobierz_uklad(prs, UKLAD_OKLADKA))
    uzyte_ph = set()

    tytul_txt = str(cfg.get("Tytul_glowny", "Biuro Optymalizacji\noraz NPS")).replace("\\n", "\n")
    meta_linie = [str(cfg.get("Departament", "")), str(cfg.get("Biuro", "")), str(cfg.get("Okres", ""))]
    meta_txt = "\n".join(x for x in meta_linie if x)

    # Tytuł główny — do natywnego placeholdera okładki lub fallback
    if UZYJ_NATYWNEGO_TYTULU and slide.shapes.title is not None:
        slide.shapes.title.text = tytul_txt
        uzyte_ph.add(slide.shapes.title.placeholder_format.idx)
    else:
        tb = slide.shapes.add_textbox(Inches(7.05), Inches(2.70), Inches(5.8), Inches(2.6))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = tytul_txt
        r.font.name = FONT_GLOWNY
        r.font.size = Pt(42)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0x0A, 0x0A, 0x0A)

    # Metadane (Departament / Biuro / Okres) — do drugiego placeholdera okładki lub w prawym dolnym rogu
    wstawiono_meta = False
    for ph in slide.placeholders:
        idx = ph.placeholder_format.idx
        if idx not in uzyte_ph and ph.has_text_frame:
            ph.text = meta_txt
            uzyte_ph.add(idx)
            wstawiono_meta = True
            break

    if not wstawiono_meta:
        meta = slide.shapes.add_textbox(Inches(8.5), Inches(6.15), Inches(4.4), Inches(1.0))
        tf_m = meta.text_frame
        tf_m.word_wrap = True
        for idx, linia in enumerate(meta_linie):
            p_m = tf_m.paragraphs[0] if idx == 0 else tf_m.add_paragraph()
            p_m.alignment = PP_ALIGN.RIGHT
            r_m = p_m.add_run()
            r_m.text = linia
            r_m.font.name = FONT_GLOWNY
            r_m.font.size = Pt(11.5)
            r_m.font.color.rgb = RGBColor(0x2B, 0x35, 0x42)

    wyczysc_puste_placeholdery(slide, pomijaj_idx=uzyte_ph)


def zbuduj_slajd_2_nps_cc_operacje(prs, df_nps, cfg, tmp_dir):
    slide = inicjalizuj_slajd_tresc(prs, "NPS CC i operacje", 2)

    ostatnie_5 = df_nps.tail(5).reset_index(drop=True)
    global_4q = df_nps.tail(13)

    naglowki = ["Tygodnie"] + ostatnie_5["Tydzien"].tolist() + [f"Wynik\nglobal {cfg.get('Kwartal', '4Q')[:2]}"]
    wiersze_def = [
        ("NPS CC", "NPS_CC", False),
        ("NPS procesy", "NPS_Procesy", False),
        ("krytycy v wszystkie ankiety NPS CC", "Krytycy_CC_proc", True),
        ("Krytycy v wszystkie ankiety NPS procesy", "Krytycy_Procesy_proc", True),
    ]

    tabela_sh = slide.shapes.add_table(5, 7, Inches(1.45), Inches(0.95), Inches(10.1), Inches(1.65))
    tbl = tabela_sh.table
    szerokosci = [3.6, 1.05, 1.05, 1.05, 1.05, 1.05, 1.25]
    for c, w in enumerate(szerokosci):
        tbl.columns[c].width = Inches(w)

    for c, h in enumerate(naglowki):
        formatuj_komorke(tbl.cell(0, c), h, rozmiar=9.5, pogrubienie=True,
                         kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_GRANAT)

    for r_idx, (etykieta, kol_df, czy_proc) in enumerate(wiersze_def, start=1):
        tlo_w = KOLOR_BIALY if r_idx % 2 == 1 else KOLOR_SZARY_ZEBRA
        formatuj_komorke(tbl.cell(r_idx, 0), etykieta, rozmiar=9.2, wyrownanie=PP_ALIGN.LEFT, kolor_tla=tlo_w)
        for c_idx in range(5):
            val = ostatnie_5[kol_df].iloc[c_idx]
            formatuj_komorke(tbl.cell(r_idx, c_idx + 1), format_pl(val, 2, czy_proc), rozmiar=9.2, kolor_tla=tlo_w)
        val_4q = global_4q[kol_df].mean()
        formatuj_komorke(tbl.cell(r_idx, 6), format_pl(val_4q, 2, czy_proc), rozmiar=9.2, pogrubienie=True, kolor_tla=tlo_w)

    img_path = os.path.join(tmp_dir, "slajd2_nps.png")
    wykres_nps_tygodniowy(df_nps, img_path)
    slide.shapes.add_picture(img_path, Inches(0.82), Inches(2.68), width=Inches(11.65))

    rr_cc = format_pl(float(cfg.get("RR_CC_tygodniowy", 12.4)), 2, True)
    rr_op = format_pl(float(cfg.get("RR_Operacje_tygodniowy", 1.72)), 2, True)
    tb = slide.shapes.add_textbox(Inches(1.2), Inches(6.72), Inches(10.8), Inches(0.4))
    p = tb.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = f"RR tygodniowy w CC {rr_cc}, RR tygodniowy operacje {rr_op}"
    r.font.name = FONT_GLOWNY
    r.font.size = Pt(14)
    r.font.color.rgb = KOLOR_SZARY_TEKST

    d_cc = df_nps["NPS_CC"].iloc[-1] - df_nps["NPS_CC"].iloc[-2]
    d_pr = df_nps["NPS_Procesy"].iloc[-1] - df_nps["NPS_Procesy"].iloc[-2]
    kier_cc = "Wzrost" if d_cc >= 0 else "Spadek"
    kier_pr = "Wzrost" if d_pr >= 0 else "Spadek"
    dodaj_notatki(
        slide,
        f"{kier_cc} NPS w CC o {format_pl(abs(d_cc), 2)} pp tydzień do tygodnia.\n"
        f"{kier_pr} NPS procesów o {format_pl(abs(d_pr), 2)} pp tydzień do tygodnia."
    )


def zbuduj_slajd_3_nps_operacje(prs, df_op, cfg):
    slide = inicjalizuj_slajd_tresc(prs, "NPS - Operacje (procesy)", 3)

    df = df_op.copy()
    df["Ankiety_T52"] = df["Krytycy_T52"] + df["Obojetni_T52"] + df["Promotorzy_T52"]
    df["NPS_T52"] = np.where(
        df["Ankiety_T52"] > 0,
        (df["Promotorzy_T52"] - df["Krytycy_T52"]) / df["Ankiety_T52"] * 100.0,
        np.nan,
    )

    naglowki = [
        "PROCES", "Krytycy\nTydzień 52", "Obojętni\nTydzień 52", "Promotorzy\nTydzień 52",
        "Response rate\nTydzień 52", "Ankiety\nzrealizowane\nIlość Tydzień 52",
        "Wynik global\n4Q", "Ankiety\nwytypowane\nglobal 4Q", "Response\nrate\nglobal 4Q", "Tydzień\n52"
    ]
    n_rows = len(df) + 2
    tbl_sh = slide.shapes.add_table(n_rows, 10, Inches(0.62), Inches(1.00), Inches(12.25), Inches(5.90))
    tbl = tbl_sh.table

    szer = [3.95, 0.82, 0.82, 0.88, 1.05, 1.05, 0.98, 1.02, 0.88, 0.80]
    for c, w in enumerate(szer):
        tbl.columns[c].width = Inches(w)

    for c, h in enumerate(naglowki):
        formatuj_komorke(tbl.cell(0, c), h, rozmiar=8.0, pogrubienie=True,
                         kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_MORSKI, margines_pion=0.02)

    for i, row in df.iterrows():
        r_idx = i + 1
        tlo = KOLOR_BIALY if i % 2 == 0 else KOLOR_SZARY_ZEBRA
        formatuj_komorke(tbl.cell(r_idx, 0), row["Proces"], rozmiar=7.4, pogrubienie=True,
                         wyrownanie=PP_ALIGN.LEFT, kolor_tla=tlo, margines_pion=0.01)
        formatuj_komorke(tbl.cell(r_idx, 1), int(row["Krytycy_T52"]), rozmiar=7.4, kolor_tla=tlo, margines_pion=0.01)
        formatuj_komorke(tbl.cell(r_idx, 2), int(row["Obojetni_T52"]), rozmiar=7.4, kolor_tla=tlo, margines_pion=0.01)
        formatuj_komorke(tbl.cell(r_idx, 3), int(row["Promotorzy_T52"]), rozmiar=7.4, kolor_tla=tlo, margines_pion=0.01)
        formatuj_komorke(tbl.cell(r_idx, 4), format_pl(row["RR_T52_proc"], 2, True), rozmiar=7.4, kolor_tla=tlo, margines_pion=0.01)
        formatuj_komorke(tbl.cell(r_idx, 5), int(row["Ankiety_T52"]), rozmiar=7.4, kolor_tla=tlo, margines_pion=0.01)

        kol_4q = kolor_heatmapy_nps(row["Wynik_global_4Q"])
        formatuj_komorke(tbl.cell(r_idx, 6), format_pl(row["Wynik_global_4Q"], 2), rozmiar=7.4,
                         pogrubienie=True, kolor_tekstu=KOLOR_BIALY, kolor_tla=kol_4q, margines_pion=0.01)
        formatuj_komorke(tbl.cell(r_idx, 7), int(row["Wytypowane_4Q"]), rozmiar=7.4, kolor_tla=tlo, margines_pion=0.01)
        formatuj_komorke(tbl.cell(r_idx, 8), format_pl(row["RR_4Q_proc"], 2, True), rozmiar=7.4, kolor_tla=tlo, margines_pion=0.01)

        if pd.notna(row["NPS_T52"]):
            kol_52 = kolor_heatmapy_nps(row["NPS_T52"])
            formatuj_komorke(tbl.cell(r_idx, 9), format_pl(row["NPS_T52"], 2), rozmiar=7.4,
                             pogrubienie=True, kolor_tekstu=KOLOR_BIALY, kolor_tla=kol_52, margines_pion=0.01)
        else:
            formatuj_komorke(tbl.cell(r_idx, 9), "-", rozmiar=7.4, kolor_tla=tlo, margines_pion=0.01)

    r_sum = n_rows - 1
    sum_k = int(df["Krytycy_T52"].sum())
    sum_o = int(df["Obojetni_T52"].sum())
    sum_p = int(df["Promotorzy_T52"].sum())
    sum_a = int(df["Ankiety_T52"].sum())
    nps_t52_all = (sum_p - sum_k) / sum_a * 100.0 if sum_a > 0 else np.nan
    nps_4q_avg = df["Wynik_global_4Q"].mean()
    sum_wyt = int(df["Wytypowane_4Q"].sum())

    tlo_s = RGBColor(0xDC, 0xE4, 0xEC)
    formatuj_komorke(tbl.cell(r_sum, 0), "Razem", rozmiar=7.8, pogrubienie=True, wyrownanie=PP_ALIGN.LEFT, kolor_tla=tlo_s)
    formatuj_komorke(tbl.cell(r_sum, 1), sum_k, rozmiar=7.8, pogrubienie=True, kolor_tla=tlo_s)
    formatuj_komorke(tbl.cell(r_sum, 2), sum_o, rozmiar=7.8, pogrubienie=True, kolor_tla=tlo_s)
    formatuj_komorke(tbl.cell(r_sum, 3), sum_p, rozmiar=7.8, pogrubienie=True, kolor_tla=tlo_s)
    formatuj_komorke(tbl.cell(r_sum, 4), format_pl(float(cfg.get("RR_Operacje_tygodniowy", 1.72)), 2, True), rozmiar=7.8, pogrubienie=True, kolor_tla=tlo_s)
    formatuj_komorke(tbl.cell(r_sum, 5), sum_a, rozmiar=7.8, pogrubienie=True, kolor_tla=tlo_s)
    formatuj_komorke(tbl.cell(r_sum, 6), format_pl(nps_4q_avg, 2), rozmiar=7.8, pogrubienie=True,
                     kolor_tekstu=KOLOR_BIALY, kolor_tla=kolor_heatmapy_nps(nps_4q_avg))
    formatuj_komorke(tbl.cell(r_sum, 7), sum_wyt, rozmiar=7.8, pogrubienie=True, kolor_tla=tlo_s)
    formatuj_komorke(tbl.cell(r_sum, 8), format_pl(df["RR_4Q_proc"].mean(), 2, True), rozmiar=7.8, pogrubienie=True, kolor_tla=tlo_s)
    formatuj_komorke(tbl.cell(r_sum, 9), format_pl(nps_t52_all, 2), rozmiar=7.8, pogrubienie=True,
                     kolor_tekstu=KOLOR_BIALY, kolor_tla=kolor_heatmapy_nps(nps_t52_all))

    idealne = df[df["NPS_T52"] == 100.0]["Proces"].tolist()
    dodaj_notatki(
        slide,
        f"NPS Operacje: W tygodniu 52 {len(idealne)} procesy osiągnęły wynik NPS na poziomie 100%: "
        + ", ".join(idealne) + "."
    )


def dodaj_tabele_hierarchiczna_2kol(slide, df, naglowek_lewy, lewa, gora, szer_l, szer_p, wys_max):
    wiersze = []
    for kat, grupa in df.groupby("Kategoria", sort=False):
        wiersze.append((kat, int(grupa["Liczba"].sum()), True))
        for _, row in grupa.iterrows():
            wiersze.append((f"   {row['Podkategoria']}", int(row["Liczba"]), False))

    n_rows = len(wiersze) + 2
    tbl_sh = slide.shapes.add_table(n_rows, 2, Inches(lewa), Inches(gora), Inches(szer_l + szer_p), Inches(min(wys_max, n_rows * 0.28)))
    tbl = tbl_sh.table
    tbl.columns[0].width = Inches(szer_l)
    tbl.columns[1].width = Inches(szer_p)

    formatuj_komorke(tbl.cell(0, 0), naglowek_lewy, rozmiar=9.5, pogrubienie=True,
                     kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_GRANAT_CIEMNY, wyrownanie=PP_ALIGN.LEFT)
    formatuj_komorke(tbl.cell(0, 1), "Liczba", rozmiar=9.5, pogrubienie=True,
                     kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_GRANAT_CIEMNY, wyrownanie=PP_ALIGN.RIGHT)

    for idx, (etykieta, liczba, czy_kat) in enumerate(wiersze, start=1):
        tlo = KOLOR_SZARY_ZEBRA if czy_kat else KOLOR_BIALY
        formatuj_komorke(tbl.cell(idx, 0), etykieta, rozmiar=8.6, pogrubienie=czy_kat,
                         wyrownanie=PP_ALIGN.LEFT, kolor_tla=tlo, margines_pion=0.015)
        formatuj_komorke(tbl.cell(idx, 1), liczba, rozmiar=8.6, pogrubienie=czy_kat,
                         wyrownanie=PP_ALIGN.RIGHT, kolor_tla=tlo, margines_pion=0.015)

    suma = int(df["Liczba"].sum())
    formatuj_komorke(tbl.cell(n_rows - 1, 0), "Suma końcowa", rozmiar=9.2, pogrubienie=True,
                     kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_MORSKI, wyrownanie=PP_ALIGN.LEFT)
    formatuj_komorke(tbl.cell(n_rows - 1, 1), suma, rozmiar=9.2, pogrubienie=True,
                     kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_MORSKI, wyrownanie=PP_ALIGN.RIGHT)
    return suma


def zbuduj_slajd_4_kategorie_krytykow(prs, df_cb, df_cc):
    slide = inicjalizuj_slajd_tresc(prs, "NPS CC – kategorie krytyków", 4)

    dodaj_tabele_hierarchiczna_2kol(
        slide, df_cb, "Punkty bólu krytyków na podstawie call back",
        lewa=0.75, gora=1.18, szer_l=4.85, szer_p=0.85, wys_max=5.6
    )
    suma_cc = dodaj_tabele_hierarchiczna_2kol(
        slide, df_cc, "Punkty bólu NPS CC",
        lewa=6.80, gora=1.18, szer_l=4.95, szer_p=0.85, wys_max=5.8
    )

    top_kat = df_cc.groupby("Kategoria")["Liczba"].sum().sort_values(ascending=False)
    opis_kat = ", ".join([f"{k} ({int(v)})" for k, v in top_kat.head(3).items()])
    dodaj_notatki(slide, f"NPS CC: W tygodniu 52 zidentyfikowano {suma_cc} ocen krytycznych, w tym najwięcej w kategoriach: {opis_kat}.")


def zbuduj_slajd_5_nps_czat(prs, df_czat, cfg, tmp_dir):
    slide = inicjalizuj_slajd_tresc(prs, "NPS - czat", 5, podtytul="NPS IKO - czat")

    img_path = os.path.join(tmp_dir, "slajd5_czat.png")
    wykres_nps_czat(df_czat, img_path)
    slide.shapes.add_picture(img_path, Inches(1.05), Inches(1.22), width=Inches(11.15))

    sr_q4 = round(df_czat.tail(3)["NPS"].mean())
    sr_q3 = round(df_czat.iloc[-6:-3]["NPS"].mean())
    ost = int(df_czat["NPS"].iloc[-1])
    pop = int(df_czat["NPS"].iloc[-2])
    rel = "jest taki sam jak w poprzednim miesiącu" if ost == pop else f"zmienił się o {ost - pop:+d} pp m/m"
    dodaj_notatki(
        slide,
        f"• NPS IKO - czat w bieżącym kwartale wynosi {sr_q4} (w {cfg.get('Poprzedni_kwartal', '3Q2026')} - {sr_q3})\n"
        f"• NPS IKO - czat w ostatnim miesiącu wynosi {ost} i {rel} ({pop})."
    )


def zbuduj_slajd_6_reklamacje(prs, df_tyg, df_mies, df_biura, df_zasw, df_karty, df_zaj, cfg, tmp_dir):
    slide = inicjalizuj_slajd_tresc(prs, "Reklamacje", 6)

    srednia_3q = int(cfg.get("Srednia_reklamacji_3Q", 1820))

    img_tyg = os.path.join(tmp_dir, "slajd6_rek_tyg.png")
    wykres_reklamacje_tyg(df_tyg, srednia_3q, img_tyg)
    slide.shapes.add_picture(img_tyg, Inches(0.65), Inches(0.98), width=Inches(5.65))

    callout = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.25), Inches(0.98), Inches(1.38), Inches(0.72))
    callout.fill.solid()
    callout.fill.fore_color.rgb = KOLOR_BIALY
    callout.line.color.rgb = KOLOR_GRANAT_CIEMNY
    callout.line.width = Pt(1.2)
    tf_c = callout.text_frame
    tf_c.word_wrap = True
    tf_c.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_c = tf_c.paragraphs[0]
    p_c.alignment = PP_ALIGN.CENTER
    r_c = p_c.add_run()
    r_c.text = f"Średnia z\n{cfg.get('Poprzedni_kwartal', '3Q2026')[:2]}26 – {srednia_3q}\nszt./tyg."
    r_c.font.name = FONT_GLOWNY
    r_c.font.size = Pt(9.5)
    r_c.font.bold = True
    r_c.font.color.rgb = KOLOR_GRANAT_CIEMNY

    n_m = len(df_mies)
    tbl_m_sh = slide.shapes.add_table(4, n_m + 1, Inches(0.72), Inches(3.65), Inches(5.85), Inches(1.35))
    tbl_m = tbl_m_sh.table
    tbl_m.columns[0].width = Inches(0.85)
    for c in range(1, n_m + 1):
        tbl_m.columns[c].width = Inches(5.0 / n_m)

    formatuj_komorke(tbl_m.cell(0, 0), "", rozmiar=8.5, kolor_tla=KOLOR_SZARY_ZEBRA)
    for c, mies in enumerate(df_mies["Miesiac"], start=1):
        formatuj_komorke(tbl_m.cell(0, c), mies, rozmiar=8.5, pogrubienie=True, kolor_tla=KOLOR_SZARY_ZEBRA)

    formatuj_komorke(tbl_m.cell(1, 0), "Bank", rozmiar=8.5, pogrubienie=True, kolor_tla=KOLOR_BIALY)
    formatuj_komorke(tbl_m.cell(2, 0), "POP", rozmiar=8.5, pogrubienie=True, kolor_tla=KOLOR_SZARY_ZEBRA)
    formatuj_komorke(tbl_m.cell(3, 0), "udział", rozmiar=8.5, pogrubienie=True, kolor_tla=KOLOR_BIALY)

    for c, row in enumerate(df_mies.itertuples(index=False), start=1):
        udzial = row.POP / row.Bank * 100.0
        formatuj_komorke(tbl_m.cell(1, c), f"{int(row.Bank)}", rozmiar=8.5, kolor_tla=KOLOR_BIALY)
        formatuj_komorke(tbl_m.cell(2, c), f"{int(row.POP)}", rozmiar=8.5, kolor_tla=KOLOR_SZARY_ZEBRA)
        formatuj_komorke(tbl_m.cell(3, c), format_pl(udzial, 2, True), rozmiar=8.5, kolor_tla=KOLOR_BIALY)

    kat_dane = [("Zaświadczenia", df_zasw), ("Karty", df_karty), ("Zajęcia", df_zaj)]
    tbl_k_sh = slide.shapes.add_table(4, 7, Inches(1.22), Inches(5.32), Inches(4.55), Inches(1.42))
    tbl_k = tbl_k_sh.table
    szer_k = [1.10, 1.35, 0.42, 0.42, 0.42, 0.42, 0.42]
    for c, w in enumerate(szer_k):
        tbl_k.columns[c].width = Inches(w)

    nag_k = ["Kategoria", "porównanie tydzień\ndo tygodnia", "T52", "T51", "T50", "T49", "T48"]
    for c, h in enumerate(nag_k):
        formatuj_komorke(tbl_k.cell(0, c), h, rozmiar=7.8, pogrubienie=True,
                         kolor_tekstu=KOLOR_BIALY, kolor_tla=RGBColor(0x11, 0x18, 0x27))

    for r_idx, (nazwa, df_kat) in enumerate(kat_dane, start=1):
        sumy = [int(df_kat[w].sum()) for w in ["T52", "T51", "T50", "T49", "T48"]]
        wow = (sumy[0] - sumy[1]) / sumy[1] * 100.0 if sumy[1] > 0 else 0.0
        kol_wow = RGBColor(0x4E, 0x7A, 0x27) if wow <= 0 else RGBColor(0xB8, 0x44, 0x2A)
        tlo_k = KOLOR_BIALY if r_idx % 2 == 1 else KOLOR_SZARY_ZEBRA

        formatuj_komorke(tbl_k.cell(r_idx, 0), nazwa, rozmiar=8.0, pogrubienie=True, kolor_tla=tlo_k)
        formatuj_komorke(tbl_k.cell(r_idx, 1), f"{wow:+.0f}%", rozmiar=8.2, pogrubienie=True,
                         kolor_tekstu=KOLOR_BIALY, kolor_tla=kol_wow)
        for c_i, val in enumerate(sumy, start=2):
            formatuj_komorke(tbl_k.cell(r_idx, c_i), val, rozmiar=8.0, kolor_tla=tlo_k)

    img_biura = os.path.join(tmp_dir, "slajd6_biura.png")
    wykres_reklamacje_biura(df_biura, img_biura)
    slide.shapes.add_picture(img_biura, Inches(6.95), Inches(1.42), width=Inches(5.85))

    ost_m = df_mies.iloc[-1]
    udzial_ost = ost_m["POP"] / ost_m["Bank"] * 100.0
    dodaj_notatki(
        slide,
        f"Średnia liczba reklamacji w {cfg.get('Poprzedni_kwartal', '3Q2026')} wyniosła ok. {srednia_3q} szt. tygodniowo.\n"
        f"W miesiącu {ost_m['Miesiac']} liczba reklamacji w banku wyniosła {int(ost_m['Bank'])}, "
        f"z czego {format_pl(udzial_ost, 2, True)} stanowiły reklamacje w POP ({int(ost_m['POP'])} szt.)."
    )


def zbuduj_slajd_top_tematy(prs, nr_slajdu, tytul_slajdu, tytul_wykresu, opiekun, df_raw, tmp_dir, nazwa_pliku_img):
    slide = inicjalizuj_slajd_tresc(prs, tytul_slajdu, nr_slajdu)

    tyg_cols = ["T52", "T51", "T50", "T49", "T48"]

    df_agg = df_raw.groupby("Temat", sort=False)[tyg_cols].sum().reset_index()
    img_path = os.path.join(tmp_dir, nazwa_pliku_img)
    wykres_top_tematy(df_agg, tytul_wykresu, img_path)
    slide.shapes.add_picture(img_path, Inches(0.68), Inches(1.15), width=Inches(5.65))

    tb_op = slide.shapes.add_textbox(Inches(1.15), Inches(6.48), Inches(4.8), Inches(0.4))
    p_op = tb_op.text_frame.paragraphs[0]
    r_op = p_op.add_run()
    r_op.text = f"Opiekun obszaru: {opiekun}"
    r_op.font.name = FONT_GLOWNY
    r_op.font.size = Pt(13)
    r_op.font.color.rgb = KOLOR_SZARY_TEKST

    wiersze = []
    for temat, grupa in df_raw.groupby("Temat", sort=False):
        podtematy = grupa[grupa["Podtemat"].fillna("").astype(str).str.strip() != ""]
        sumy_t = [int(grupa[c].sum()) for c in tyg_cols]
        wiersze.append((temat, sumy_t, True))
        if len(podtematy) > 0:
            for _, row in podtematy.iterrows():
                vals = [int(row[c]) for c in tyg_cols]
                wiersze.append((f"  {row['Podtemat']}", vals, False))

    n_rows = len(wiersze) + 2
    rozmiar_czcionki = 7.8 if n_rows <= 18 else (6.9 if n_rows <= 26 else 6.1)
    marg_p = 0.012 if n_rows <= 20 else 0.005

    tbl_sh = slide.shapes.add_table(n_rows, 7, Inches(6.55), Inches(1.18), Inches(6.25), Inches(min(5.75, n_rows * 0.24)))
    tbl = tbl_sh.table
    szer = [3.15, 0.45, 0.45, 0.45, 0.45, 0.45, 0.85]
    for c, w in enumerate(szer):
        tbl.columns[c].width = Inches(w)

    nag = ["Etykiety wierszy", "52", "51", "50", "49", "48", "Suma\nkońcowa"]
    for c, h in enumerate(nag):
        formatuj_komorke(tbl.cell(0, c), h, rozmiar=8.0, pogrubienie=True,
                         kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_GRANAT_CIEMNY,
                         wyrownanie=PP_ALIGN.LEFT if c == 0 else PP_ALIGN.RIGHT, margines_pion=0.015)

    for idx, (etykieta, vals, czy_kat) in enumerate(wiersze, start=1):
        tlo = KOLOR_SZARY_ZEBRA if czy_kat else KOLOR_BIALY
        formatuj_komorke(tbl.cell(idx, 0), etykieta, rozmiar=rozmiar_czcionki, pogrubienie=czy_kat,
                         wyrownanie=PP_ALIGN.LEFT, kolor_tla=tlo, margines_pion=marg_p)
        for c_i, v in enumerate(vals, start=1):
            formatuj_komorke(tbl.cell(idx, c_i), "" if v == 0 else v, rozmiar=rozmiar_czcionki,
                             pogrubienie=czy_kat, wyrownanie=PP_ALIGN.RIGHT, kolor_tla=tlo, margines_pion=marg_p)
        formatuj_komorke(tbl.cell(idx, 6), sum(vals), rozmiar=rozmiar_czcionki,
                         pogrubienie=czy_kat, wyrownanie=PP_ALIGN.RIGHT, kolor_tla=tlo, margines_pion=marg_p)

    sumy_all = [int(df_raw[c].sum()) for c in tyg_cols]
    formatuj_komorke(tbl.cell(n_rows - 1, 0), "Suma końcowa", rozmiar=8.0, pogrubienie=True,
                     kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_MORSKI, wyrownanie=PP_ALIGN.LEFT, margines_pion=0.015)
    for c_i, v in enumerate(sumy_all, start=1):
        formatuj_komorke(tbl.cell(n_rows - 1, c_i), v, rozmiar=8.0, pogrubienie=True,
                         kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_MORSKI, wyrownanie=PP_ALIGN.RIGHT, margines_pion=0.015)
    formatuj_komorke(tbl.cell(n_rows - 1, 6), sum(sumy_all), rozmiar=8.0, pogrubienie=True,
                     kolor_tekstu=KOLOR_BIALY, kolor_tla=KOLOR_MORSKI, wyrownanie=PP_ALIGN.RIGHT, margines_pion=0.015)

    top_t52 = df_agg.sort_values("T52", ascending=False).iloc[0]
    dodaj_notatki(
        slide,
        f"W analizowanym tygodniu (T52) w obszarze „{tytul_wykresu}” odnotowano łącznie {sumy_all[0]} reklamacji. "
        f"Najczęstszym tematem było: {top_t52['Temat']} ({int(top_t52['T52'])} zgłoszeń)."
    )


def zbuduj_slajd_10_uzyski(prs, df_inic, df_stat, cfg):
    slide = inicjalizuj_slajd_tresc(prs, "Stopień realizacji celów – uzyski", 10)

    n_l = len(df_inic) + 1
    tbl_l_sh = slide.shapes.add_table(n_l, 9, Inches(0.68), Inches(1.18), Inches(7.25), Inches(5.35))
    tbl_l = tbl_l_sh.table
    szer_l = [0.58, 1.25, 0.45, 0.65, 0.65, 0.65, 0.78, 1.02, 1.22]
    for c, w in enumerate(szer_l):
        tbl_l.columns[c].width = Inches(w)

    tbl_l.cell(0, 0).merge(tbl_l.cell(0, 1))
    nag_l = [
        (0, "Inicjator uzysku"), (2, "0%"), (3, "80%"), (4, "100%"), (5, "120%"),
        (6, "FTE realne"), (7, "Realizacja\ncelu\nindywidual-\nnego"), (8, "Łączna realizacja\ncelu (odcięcie\n120%)")
    ]
    for c, h in nag_l:
        tlo_h = KOLOR_NIEBIESKI_JASNY if c == 8 else KOLOR_SZARY_ZEBRA
        formatuj_komorke(tbl_l.cell(0, c), h, rozmiar=8.2, pogrubienie=True, kolor_tla=tlo_h, kolor_ramki="334155")

    for i, row in df_inic.iterrows():
        r_idx = i + 1
        czy_razem = str(row["Grupa"]).upper() == "RAZEM"
        tlo_b = KOLOR_SZARY_ZEBRA if czy_razem else KOLOR_BIALY

        if czy_razem:
            tbl_l.cell(r_idx, 0).merge(tbl_l.cell(r_idx, 1))
            formatuj_komorke(tbl_l.cell(r_idx, 0), "Razem", rozmiar=8.2, pogrubienie=True,
                             wyrownanie=PP_ALIGN.LEFT, kolor_tla=tlo_b, kolor_ramki="334155")
        else:
            formatuj_komorke(tbl_l.cell(r_idx, 0), row["Grupa"], rozmiar=8.0, pogrubienie=False,
                             kolor_tla=KOLOR_BIALY, kolor_ramki="334155")
            formatuj_komorke(tbl_l.cell(r_idx, 1), row["Inicjator"], rozmiar=8.0, wyrownanie=PP_ALIGN.LEFT,
                             kolor_tla=tlo_b, kolor_ramki="334155")

        formatuj_komorke(tbl_l.cell(r_idx, 2), int(row["Cel_0"]), rozmiar=8.0, pogrubienie=czy_razem, kolor_tla=tlo_b, kolor_ramki="334155")
        formatuj_komorke(tbl_l.cell(r_idx, 3), format_pl(row["Cel_80"], 2), rozmiar=8.0, pogrubienie=czy_razem, kolor_tla=tlo_b, kolor_ramki="334155")
        formatuj_komorke(tbl_l.cell(r_idx, 4), format_pl(row["Cel_100"], 2), rozmiar=8.0, pogrubienie=czy_razem, kolor_tla=tlo_b, kolor_ramki="334155")
        formatuj_komorke(tbl_l.cell(r_idx, 5), format_pl(row["Cel_120"], 2), rozmiar=8.0, pogrubienie=czy_razem, kolor_tla=tlo_b, kolor_ramki="334155")
        formatuj_komorke(tbl_l.cell(r_idx, 6), format_pl(row["FTE_realne"], 2), rozmiar=8.2, pogrubienie=True,
                         kolor_tla=KOLOR_ZOLTY_SUMA if czy_razem else tlo_b, kolor_ramki="334155")
        formatuj_komorke(tbl_l.cell(r_idx, 7), format_pl(row["Realizacja_ind_proc"], 2, True), rozmiar=8.0,
                         pogrubienie=czy_razem, kolor_tla=tlo_b, kolor_ramki="334155")
        formatuj_komorke(tbl_l.cell(r_idx, 8), format_pl(row["Laczna_realizacja_proc"], 2, True), rozmiar=8.0,
                         pogrubienie=czy_razem, kolor_tla=KOLOR_NIEBIESKI_JASNY, kolor_ramki="334155")

    grupy = df_inic["Grupa"].tolist()
    start = 0
    while start < len(grupy):
        g = grupy[start]
        end = start
        while end + 1 < len(grupy) and grupy[end + 1] == g:
            end += 1
        if end > start and str(g).upper() != "RAZEM":
            tbl_l.cell(start + 1, 0).merge(tbl_l.cell(end + 1, 0))
            formatuj_komorke(tbl_l.cell(start + 1, 0), g, rozmiar=8.2, pogrubienie=True,
                             kolor_tla=KOLOR_BIALY, kolor_ramki="334155")
        start = end + 1

    n_r = len(df_stat) + 2
    tbl_r_sh = slide.shapes.add_table(n_r, 3, Inches(8.65), Inches(1.18), Inches(3.85), Inches(4.55))
    tbl_r = tbl_r_sh.table
    tbl_r.columns[0].width = Inches(1.95)
    tbl_r.columns[1].width = Inches(0.90)
    tbl_r.columns[2].width = Inches(1.00)

    for c, h in enumerate(["Status inicjatywy", "fte_realne", "fte_potencjalne"]):
        formatuj_komorke(tbl_r.cell(0, c), h, rozmiar=8.5, pogrubienie=True, kolor_tla=KOLOR_SZARY_ZEBRA, kolor_ramki="334155")

    for i, row in df_stat.iterrows():
        r_idx = i + 1
        formatuj_komorke(tbl_r.cell(r_idx, 0), row["Status_inicjatywy"], rozmiar=8.2,
                         wyrownanie=PP_ALIGN.LEFT, kolor_tla=KOLOR_BIALY, kolor_ramki="334155")
        formatuj_komorke(tbl_r.cell(r_idx, 1), format_pl(row["fte_realne"], 2), rozmiar=8.2,
                         kolor_tla=KOLOR_BIALY, kolor_ramki="334155")
        formatuj_komorke(tbl_r.cell(r_idx, 2), format_pl(row["fte_potencjalne"], 2), rozmiar=8.2,
                         kolor_tla=KOLOR_BIALY, kolor_ramki="334155")

    formatuj_komorke(tbl_r.cell(n_r - 1, 0), "Razem", rozmiar=8.4, pogrubienie=True,
                     wyrownanie=PP_ALIGN.LEFT, kolor_tla=KOLOR_SZARY_ZEBRA, kolor_ramki="334155")
    formatuj_komorke(tbl_r.cell(n_r - 1, 1), format_pl(df_stat["fte_realne"].sum(), 2), rozmiar=8.4,
                     pogrubienie=True, kolor_tla=KOLOR_SZARY_ZEBRA, kolor_ramki="334155")
    formatuj_komorke(tbl_r.cell(n_r - 1, 2), format_pl(df_stat["fte_potencjalne"].sum(), 2), rozmiar=8.4,
                     pogrubienie=True, kolor_tla=KOLOR_SZARY_ZEBRA, kolor_ramki="334155")

    dodaj_notatki(slide, f"Dane za {cfg.get('Kwartal', '4Q2026')}.")


def zbuduj_slajd_11_zadania_bo(prs, df_zad):
    slide = inicjalizuj_slajd_tresc(prs, "Zadania Biura Optymalizacji", 11)

    tb = slide.shapes.add_textbox(Inches(0.95), Inches(1.15), Inches(11.3), Inches(5.80))
    tf = tb.text_frame
    tf.word_wrap = True

    for idx, row in df_zad.iterrows():
        p_nag = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p_nag.space_before = Pt(14 if idx > 0 else 4)
        p_nag.space_after = Pt(2)

        r_ico = p_nag.add_run()
        r_ico.text = "➤  "
        r_ico.font.name = FONT_GLOWNY
        r_ico.font.size = Pt(15)
        r_ico.font.bold = True
        r_ico.font.color.rgb = KOLOR_GRANAT

        r_t = p_nag.add_run()
        r_t.text = str(row["Naglowek_zadania"])
        r_t.font.name = FONT_GLOWNY
        r_t.font.size = Pt(15)
        r_t.font.bold = True
        r_t.font.color.rgb = RGBColor(0x11, 0x18, 0x27)

        p_opis = tf.add_paragraph()
        p_opis.space_before = Pt(0)
        p_opis.space_after = Pt(4)
        r_o = p_opis.add_run()
        r_o.text = f"      {row['Status_opis']}"
        r_o.font.name = FONT_GLOWNY
        r_o.font.size = Pt(14.5)
        r_o.font.color.rgb = RGBColor(0x33, 0x41, 0x55)


# =============================================================================
# GŁÓWNA FUNKCJA URUCHOMIENIOWA
# =============================================================================
def main():
    if "--sprawdz-szablon" in sys.argv:
        sprawdz_szablon(PLIK_SZABLONU)
        return

    if not os.path.exists(PLIK_SZABLONU):
        raise FileNotFoundError(
            f"Nie znaleziono pliku szablonu '{PLIK_SZABLONU}'.\n"
            f"1. Otwórz swoją firmową prezentację w PowerPoincie, usuń stare slajdy (zostaw sam Wzorzec slajdów) "
            f"i zapisz jako '{PLIK_SZABLONU}' w tym folderze.\n"
            f"2. Następnie uruchom: python {os.path.basename(__file__)} --sprawdz-szablon"
        )

    if not os.path.exists(PLIK_DANYCH):
        raise FileNotFoundError(
            f"Nie znaleziono pliku z danymi '{PLIK_DANYCH}'. Upewnij się, że leży w tym samym folderze co skrypt."
        )

    print(f"Wczytuję szablon: {PLIK_SZABLONU} ...")
    prs = Presentation(PLIK_SZABLONU)

    if USUN_ISTNIEJACE_SLAJDY_Z_SZABLONU and len(prs.slides) > 0:
        print(f"Usuwam {len(prs.slides)} istniejących slajdów z szablonu (Wzorzec slajdów zostaje zachowany)...")
        usun_wszystkie_slajdy(prs)

    print(f"Wczytuję dane z pliku: {PLIK_DANYCH} ...")
    arkusze = pd.read_excel(PLIK_DANYCH, sheet_name=None)
    cfg = dict(zip(arkusze["Konfiguracja"]["Parametr"], arkusze["Konfiguracja"]["Wartosc"]))

    with tempfile.TemporaryDirectory() as tmp_dir:
        print("Generuję slajd 1/11: Okładka...")
        zbuduj_slajd_1_okladka(prs, cfg)

        print("Generuję slajd 2/11: NPS CC i operacje...")
        zbuduj_slajd_2_nps_cc_operacje(prs, arkusze["NPS_Tygodniowy"], cfg, tmp_dir)

        print("Generuję slajd 3/11: NPS - Operacje (procesy)...")
        zbuduj_slajd_3_nps_operacje(prs, arkusze["NPS_Operacje"], cfg)

        print("Generuję slajd 4/11: NPS CC – kategorie krytyków...")
        zbuduj_slajd_4_kategorie_krytykow(prs, arkusze["NPS_CC_Krytycy_CB"], arkusze["NPS_CC_Krytycy_CC"])

        print("Generuję slajd 5/11: NPS - czat...")
        zbuduj_slajd_5_nps_czat(prs, arkusze["NPS_Czat"], cfg, tmp_dir)

        print("Generuję slajd 6/11: Reklamacje...")
        zbuduj_slajd_6_reklamacje(
            prs,
            arkusze["Reklamacje_Tyg"],
            arkusze["Reklamacje_Mies"],
            arkusze["Reklamacje_Biura"],
            arkusze["Top_Zaswiadczenia"],
            arkusze["Top_Karty"],
            arkusze["Top_Zajecia"],
            cfg,
            tmp_dir,
        )

        print("Generuję slajd 7/11: Top tematy z reklamacji zaświadczeń...")
        zbuduj_slajd_top_tematy(
            prs, 7, "Top tematy z REKLAMACJI zaświadczeń", "Top tematy z zaświadczeń",
            cfg.get("Opiekun_zaswiadczenia", "Opiekun 1"), arkusze["Top_Zaswiadczenia"],
            tmp_dir, "slajd7_zasw.png"
        )

        print("Generuję slajd 8/11: Top tematy z reklamacji kart...")
        zbuduj_slajd_top_tematy(
            prs, 8, "Top tematy z REKLAMACJI kart", "Top tematy z kart",
            cfg.get("Opiekun_karty", "Opiekun 2"), arkusze["Top_Karty"],
            tmp_dir, "slajd8_karty.png"
        )

        print("Generuję slajd 9/11: Top tematy z zajęć...")
        zbuduj_slajd_top_tematy(
            prs, 9, "Top tematy z zajęć", "Top tematy z zajęć",
            cfg.get("Opiekun_zajecia", "Opiekun 3"), arkusze["Top_Zajecia"],
            tmp_dir, "slajd9_zajecia.png"
        )

        print("Generuję slajd 10/11: Stopień realizacji celów – uzyski...")
        zbuduj_slajd_10_uzyski(prs, arkusze["Uzyski_Inicjatorzy"], arkusze["Uzyski_Statusy"], cfg)

        print("Generuję slajd 11/11: Zadania Biura Optymalizacji...")
        zbuduj_slajd_11_zadania_bo(prs, arkusze["Zadania_BO"])

        prs.save(PLIK_WYJSCIOWY)
        print(f"Gotowe! Zapisano prezentację: {PLIK_WYJSCIOWY} ({len(prs.slides)} slajdów)")


if __name__ == "__main__":
    main()
