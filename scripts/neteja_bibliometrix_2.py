#!/usr/bin/env python3
"""
Neteja del fitxer bibliometrix (WoS + Scopus fusionats i cribats) per a
l'anàlisi de co-citació i d'autors a biblioshiny.

Què fa:
  1. Referències citades (camp CR):
     - Recupera les referències dels registres que provenen de Scopus a partir
       de l'exportació CSV de Scopus (el .bib no les porta bé).
     - Converteix les referències de WoS i de Scopus a un mateix format.
     - Identifica cada obra citada per: primer autor + any + inicials de la font
       (revista o llibre). Així s'unifiquen les dues bases de dades i es
       distingeixen obres diferents d'un mateix autor i any.
     - Elimina les referències ANONYMOUS i les que no tenen autor o any.
  2. Autors (camps AU, AF, SR):
     - Repara noms partits en dos ("NOTA; LAURA" -> "NOTA LAURA").
     - Repara cognoms compostos ("DI F A" -> "DI FABIO A").
     - Aplica una taula curta d'equivalències revisades (p. ex. MAREE K -> MAREE J).
  3. Paraules clau (DE, ID, KW_Merged) i títol/resum (TI, AB):
     - Unifica guions ("LIFE-DESIGN" -> "LIFE DESIGN") i grafia britànica/americana
       ("COUNSELLING" -> "COUNSELING").

Ús:
  python neteja_bibliometrix.py --excel FITXER_CRIBAT.xlsx --scopus EXPORT_SCOPUS.csv --out carpeta_sortida

Requisits: Python 3.9+, pandas, openpyxl  (pip install pandas openpyxl)
"""

import argparse
import collections
import re
import sys
import unicodedata
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------------------
# Configuració
# ---------------------------------------------------------------------------

# Considerar "LIFE DESIGNING" el mateix concepte que "LIFE DESIGN" a les paraules clau.
UNIFICAR_LIFE_DESIGNING = False

# Equivalències d'autors revisades a mà (mateixa persona escrita de maneres diferents).
# Clau: forma que apareix (nom complet AF, o forma curta AU). Valor: forma curta correcta.
EQUIVALENCIES_AUTORS = {
    # Kobus és el nom amb què signa Jacobus Gideon Maree
    "MAREE KOBUS": "MAREE J",
    "MAREE K": "MAREE J",
    # Nom i cognom invertits a l'origen
    "LAURA NOTA": "NOTA L",
    # Cognoms portuguesos / compostos mal separats a l'origen
    "DA CONCEIÇÃO COROPOS UVALDO MARIA": "UVALDO M",
    "DA CONCEICAO COROPOS UVALDO MARIA": "UVALDO M",
    "DE OLIVEIRA SILVA FONÇATTI GUILHERME": "FONCATTI G",
    "DE OLIVEIRA SILVA FONCATTI GUILHERME": "FONCATTI G",
    "SILVA FONCATTI GUILHERME DE OLIVEIRA": "FONCATTI G",
    # Donna San Antonio (cognom "San Antonio")
    "ANTONIO DONNA SAN": "SAN ANTONIO D",
    "ANTONIO DONNA M SAN": "SAN ANTONIO D",
}

# Partícules que formen part del cognom
PARTICULES = {"DI", "DE", "DA", "DO", "DOS", "DAS", "DEL", "DELLA", "DELLO", "VAN", "VON",
              "DER", "DEN", "LA", "LE", "SAN", "SANTA", "MC", "MAC", "ST", "TEN", "TER"}

# Paraules buides per calcular les inicials de la font
STOP = set("OF THE AND IN FOR A AN ON TO AT BY FROM WITH DE LA LE LES DES DU ET EN Y DEL DI E".split())
ABREVIATURES_FONT = {"HDB": "HANDBOOK", "HANDB": "HANDBOOK"}

# Grafia britànica -> americana (paraules senceres)
UK_US = {
    "COUNSELLING": "COUNSELING", "COUNSELLOR": "COUNSELOR", "COUNSELLORS": "COUNSELORS",
    "COUNSELLED": "COUNSELED", "BEHAVIOUR": "BEHAVIOR", "BEHAVIOURS": "BEHAVIORS",
    "BEHAVIOURAL": "BEHAVIORAL", "ORGANISATION": "ORGANIZATION", "ORGANISATIONS": "ORGANIZATIONS",
    "ORGANISATIONAL": "ORGANIZATIONAL", "PROGRAMME": "PROGRAM", "PROGRAMMES": "PROGRAMS",
    "LABOUR": "LABOR", "CENTRE": "CENTER", "CENTRES": "CENTERS", "ANALYSE": "ANALYZE",
    "PRACTISE": "PRACTICE", "UTILISATION": "UTILIZATION", "WELLBEING": "WELL BEING",
}

# bibliometrix descarta referències de 10 caràcters o menys
MIN_LONGITUD_ETIQUETA = 11


# ---------------------------------------------------------------------------
# Utilitats
# ---------------------------------------------------------------------------

def ascii_maj(s: str) -> str:
    return unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().upper()


def inicials_font(font: str) -> str:
    """'Journal of Vocational Behavior' i 'J VOCAT BEHAV' -> 'JVB'."""
    paraules = re.sub(r"[^A-Z0-9 ]", " ", ascii_maj(font).replace("&", " ")).split()
    paraules = [ABREVIATURES_FONT.get(p, p) for p in paraules]
    paraules = [p for p in paraules if p not in STOP and not p.isdigit()]
    return "".join(p[0] for p in paraules)[:6]


def autor_curt(nom: str) -> str | None:
    """Converteix un nom d'autor citat a 'COGNOM I'.
    Accepta 'SAVICKAS ML', 'Savickas M.L.', 'DI FABIO A', 'BAUMAN ZYGMUNT'."""
    t = ascii_maj(nom).replace(".", " ").replace(",", " ").split()
    t = [re.sub(r"[^A-Z\-']", "", x) for x in t]
    t = [x for x in t if x]
    if not t:
        return None
    cognom = [x for x in t if len(x) > 1]
    inicials = [x for x in t if len(x) == 1]
    if not inicials and len(cognom) > 1:
        ultim = cognom[-1]
        resta = cognom[:-1]
        # 'SAVICKAS ML' (inicials enganxades) o 'BAUMAN ZYGMUNT' (nom sencer)
        if not all(r in PARTICULES for r in resta):
            inicials = [ultim[0]]
            cognom = resta
    if not cognom:
        return None
    return f"{' '.join(cognom)} {inicials[0] if inicials else ''}".strip()


def clau_cognom(a: str) -> str:
    """Clau per agrupar variants d'escriptura: 'DI FABIO A' i 'DIFABIO A' -> 'DIFABIO A'."""
    parts = a.rsplit(" ", 1)
    if len(parts) == 2 and len(parts[1]) == 1:
        return re.sub(r"[ \-']", "", parts[0]) + " " + parts[1]
    return re.sub(r"[ \-']", "", a)


def norm_titol(s) -> str:
    return re.sub(r"[^a-z0-9]", "", ascii_maj(s).lower())


# ---------------------------------------------------------------------------
# 1. Referències citades
# ---------------------------------------------------------------------------

def parse_ref_wos(r: str):
    """'SAVICKAS ML, 2009, J VOCAT BEHAV, V75, P239, DOI ...' -> (autor, any, font)."""
    p = [x.strip() for x in r.split(",")]
    if len(p) < 2 or "ANONYMOUS" in p[0].upper():
        return None
    if not re.fullmatch(r"\d{4}", p[1]):
        return None
    a = autor_curt(p[0])
    if not a:
        return None
    font = p[2] if len(p) > 2 and not re.match(r"^(V\d|P\d|DOI\b)", p[2]) else ""
    return a, p[1], font


def split_refs_scopus(s: str):
    # Scopus separa referències i també autors amb ';'. Cada referència acaba en '(any)'.
    return [x.strip() for x in re.split(r"(?<=\(\d{4}\));\s*", s) if x.strip()]


def parse_ref_scopus(r: str):
    """'Savickas M.L.; Nota L., Life designing: ..., Journal of Vocational Behavior, 75, 3, pp. 239-250, (2009)'"""
    m = re.search(r"\((\d{4})\)\s*$", r)
    if not m:
        return None
    cos = r[: m.start()].strip().rstrip(",")
    p = [x.strip() for x in cos.split(", ")]
    if not p or "ANONYMOUS" in p[0].upper():
        return None
    a = autor_curt(p[0].split(";")[0])
    if not a:
        return None
    # La font és el camp just abans del volum/pàgines; si no n'hi ha, és un llibre: s'usa el títol
    num = [j for j, x in enumerate(p) if j > 1 and re.match(r"^(pp?\.|\d+$)", x)]
    font = p[num[0] - 1] if num else (p[1] if len(p) > 1 else "")
    return a, m.group(1), font


def etiqueta_font(fonts_wos: collections.Counter, fonts_sco: collections.Counter) -> str:
    """Nom de font que es mostrarà al node: preferim l'abreviatura de WoS (format bibliometrix)."""
    if fonts_wos:
        f = fonts_wos.most_common(1)[0][0]
    elif fonts_sco:
        f = fonts_sco.most_common(1)[0][0]
    else:
        return "N/A"
    f = re.sub(r"[^A-Z0-9 \-&]", " ", ascii_maj(f))
    f = re.sub(r"\s+", " ", f).strip()
    return f[:40].strip() or "N/A"


def processa_referencies(df: pd.DataFrame, sc: pd.DataFrame, equiv_autors: dict):
    sc_per_titol = {norm_titol(t): r for t, r in zip(sc["Title"], sc["References"]) if isinstance(r, str)}
    sc_per_doi = {str(d).lower(): r for d, r in zip(sc["DOI"], sc["References"])
                  if isinstance(r, str) and isinstance(d, str)}

    registres = []      # (fila, autor, any, font, base, text_original)
    font_refs = {}      # fila -> d'on surten les referències
    descartades = collections.Counter()

    for i, row in df.iterrows():
        cr = row.get("CR_raw")
        te_wos = isinstance(cr, str) and cr.strip().lower() not in ("", "none")
        if te_wos:
            font_refs[i] = "WoS (CR_raw)"
            for x in cr.split(";"):
                if not x.strip():
                    continue
                k = parse_ref_wos(x)
                if k:
                    registres.append((i, *k, "WoS", x.strip()))
                else:
                    descartades["ANONYMOUS" if "ANONYMOUS" in x.upper() else "sense autor/any"] += 1
        else:
            refs = sc_per_doi.get(str(row.get("DI")).lower()) or sc_per_titol.get(norm_titol(row.get("TI")))
            if refs:
                font_refs[i] = "Scopus CSV"
                for x in split_refs_scopus(refs):
                    k = parse_ref_scopus(x)
                    if k:
                        registres.append((i, *k, "Scopus", x))
                    else:
                        descartades["ANONYMOUS" if "ANONYMOUS" in x.upper() else "sense autor/any"] += 1
            else:
                font_refs[i] = "sense referències"

    # Normalització d'autors citats: equivalències + variants d'espais/guions
    def aplica_equiv(a):
        return equiv_autors.get(a, a)
    registres = [(i, aplica_equiv(a), y, f, b, t) for i, a, y, f, b, t in registres]
    formes = collections.defaultdict(collections.Counter)
    for _, a, *_ in registres:
        formes[clau_cognom(a)][a] += 1
    forma_canonica = {k: c.most_common(1)[0][0] for k, c in formes.items()}

    # Agrupació per autor + any, i dins de cada grup, per inicials de la font
    grups = collections.defaultdict(collections.Counter)
    for _, a, y, f, *_ in registres:
        grups[(clau_cognom(a), y)][inicials_font(f)] += 1

    canon = {}
    for ay, compt in grups.items():
        reps = []
        for s in sorted(compt, key=lambda s: (-compt[s], s)):
            trobat = None
            for rp in reps:
                if s == rp or (s and rp and min(len(s), len(rp)) >= 2 and (s.startswith(rp) or rp.startswith(s))):
                    trobat = rp
                    break
            if trobat is None:
                reps.append(s)
                trobat = s
            canon[(ay, s)] = trobat
        # Referència sense font: si l'autor-any només té una obra identificada, s'hi assigna
        no_buits = [r for r in reps if r]
        if "" in compt and len(no_buits) == 1:
            canon[(ay, "")] = no_buits[0]

    # Etiqueta final de cada obra
    fonts_w = collections.defaultdict(collections.Counter)
    fonts_s = collections.defaultdict(collections.Counter)
    for _, a, y, f, b, _ in registres:
        ay = (clau_cognom(a), y)
        k = (ay, canon[(ay, inicials_font(f))])
        if f:
            (fonts_w if b == "WoS" else fonts_s)[k][f] += 1
    etiqueta = {}
    for _, a, y, f, b, _ in registres:
        ay = (clau_cognom(a), y)
        k = (ay, canon[(ay, inicials_font(f))])
        if k not in etiqueta:
            e = f"{forma_canonica[ay[0]]}, {y}, {etiqueta_font(fonts_w[k], fonts_s[k])}"
            e = e.replace(";", ",")
            if len(e) < MIN_LONGITUD_ETIQUETA:
                e += " (REF)"
            etiqueta[k] = e
    # Garantir que dues obres diferents no comparteixin etiqueta
    per_etiqueta = collections.defaultdict(list)
    for k, e in etiqueta.items():
        per_etiqueta[e].append(k)
    for e, ks in per_etiqueta.items():
        if len(ks) > 1:
            for k in ks:
                etiqueta[k] = f"{e} [{k[1] or 'SF'}]"

    # Construcció del camp CR (sense duplicats dins d'un mateix document)
    cr_nou = collections.defaultdict(list)
    log = []
    for i, a, y, f, b, t in registres:
        ay = (clau_cognom(a), y)
        e = etiqueta[(ay, canon[(ay, inicials_font(f))])]
        if e not in cr_nou[i]:
            cr_nou[i].append(e)
        log.append({"fila": i + 2, "document": df.at[i, "SR"], "base": b,
                    "referencia_original": t[:300], "obra_unificada": e})

    return cr_nou, font_refs, descartades, pd.DataFrame(log)


# ---------------------------------------------------------------------------
# 2. Autors
# ---------------------------------------------------------------------------

def curt_des_de_complet(nom_complet: str) -> str:
    """'DI FABIO ANNAMARIA' -> 'DI FABIO A';  'NOTA LAURA' -> 'NOTA L'."""
    t = nom_complet.split()
    if not t:
        return nom_complet
    cognom = [t[0]]
    j = 1
    while cognom[-1] in PARTICULES and j < len(t):
        cognom.append(t[j])
        j += 1
    ini = ascii_maj(t[j])[0] if j < len(t) else ""
    return f"{ascii_maj(' '.join(cognom))} {ini}".strip()


def processa_autors(df: pd.DataFrame):
    canvis = []
    nous_au, nous_af = [], []
    for i, row in df.iterrows():
        au = [x.strip() for x in str(row["AU"]).split(";")] if isinstance(row["AU"], str) else []
        af_raw = str(row["AF"]).split(";") if isinstance(row["AF"], str) else []
        if len(au) != len(af_raw):
            nous_au.append(row["AU"]); nous_af.append(row["AF"]); continue
        au_out, af_out = [], []
        k = 0
        while k < len(af_raw):
            f = af_raw[k].strip()
            a = au[k]
            seg = af_raw[k + 1] if k + 1 < len(af_raw) else None
            # Regla 1: nom partit en dos ("SORESI; SALVATORE" o "GINEVRA MARIA; CRISTINA")
            if seg is not None and seg.startswith(" ") and (
                    len(f.split()) == 1 or len(seg.split()) == 1):
                f_nou = f"{f} {seg.strip()}"
                a_nou = curt_des_de_complet(f_nou)
                canvis.append({"fila": i + 2, "regla": "nom partit en dos",
                               "abans": f"{a}; {au[k + 1]}", "despres": a_nou, "nom_complet": f_nou})
                f, a = f_nou, a_nou
                k += 1
            # Regla 2: cognom compost amb partícula ("DI F A" -> "DI FABIO A")
            elif a.split() and a.split()[0] in PARTICULES and len(f.split()) > 1:
                a_nou = curt_des_de_complet(f)
                if a_nou != a:
                    canvis.append({"fila": i + 2, "regla": "cognom compost",
                                   "abans": a, "despres": a_nou, "nom_complet": f})
                    a = a_nou
            # Regla 3: equivalències revisades
            for clau in (ascii_maj(f), f, a):
                if clau in EQUIVALENCIES_AUTORS:
                    a_nou = EQUIVALENCIES_AUTORS[clau]
                    if a_nou != a:
                        canvis.append({"fila": i + 2, "regla": "equivalència revisada",
                                       "abans": a, "despres": a_nou, "nom_complet": f})
                        a = a_nou
                    break
            au_out.append(a)
            af_out.append(f)
            k += 1
        nous_au.append(";".join(au_out))
        nous_af.append(";".join(af_out))
    return nous_au, nous_af, pd.DataFrame(canvis)


# ---------------------------------------------------------------------------
# 3. Paraules clau i text
# ---------------------------------------------------------------------------

def norm_terme(t: str) -> str:
    t = t.strip().upper()
    t = re.sub(r"\s*-\s*", " ", t)          # guions -> espai
    t = re.sub(r"\s+", " ", t)
    t = " ".join(UK_US.get(w, w) for w in t.split(" "))
    if UNIFICAR_LIFE_DESIGNING:
        t = re.sub(r"\bLIFE DESIGNING\b", "LIFE DESIGN", t)
    return t


def norm_camp_kw(valor, log, camp, fila):
    if not isinstance(valor, str) or not valor.strip():
        return valor
    out = []
    for t in valor.split(";"):
        if not t.strip():
            continue
        n = norm_terme(t)
        if n != t.strip().upper():
            log[(camp, t.strip().upper(), n)] += 1
        if n not in out:
            out.append(n)
    return ";".join(out)


def norm_text(valor):
    if not isinstance(valor, str):
        return valor
    v = re.sub(r"\bLIFE\s*-\s*DESIGN", "LIFE DESIGN", valor, flags=re.I)
    for uk, us in UK_US.items():
        v = re.sub(rf"\b{uk}\b", us, v, flags=re.I)
    return v


# ---------------------------------------------------------------------------
# Principal
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--excel", required=True, help="Excel bibliometrix cribat (WoS+Scopus)")
    ap.add_argument("--scopus", required=True, help="Exportació CSV de Scopus (amb referències)")
    ap.add_argument("--out", default=".", help="Carpeta de sortida")
    args = ap.parse_args()

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    df = pd.read_excel(args.excel)
    sc = pd.read_csv(args.scopus, encoding="utf-8-sig")
    n_ini = len(df)

    # --- Autors
    au, af, log_autors = processa_autors(df)
    df["AU"], df["AF"] = au, af
    # SR = primer autor, any, revista (format bibliometrix), sense duplicats
    sr = [f"{str(a).split(';')[0]}, {py}, {j9}" for a, py, j9 in zip(df["AU"], df["PY"], df["J9"])]
    vist = collections.Counter()
    sr_unic = []
    for s in sr:
        vist[s] += 1
        sr_unic.append(s if vist[s] == 1 else f"{s}-{vist[s]}")
    df["SR"] = sr_unic
    df["SR_FULL"] = sr_unic

    # --- Referències
    equiv_refs = {k: v for k, v in EQUIVALENCIES_AUTORS.items() if len(k.split()) == 2 and len(k.split()[1]) == 1}
    cr_nou, font_refs, descartades, log_refs = processa_referencies(df, sc, equiv_refs)
    df["CR"] = [";".join(cr_nou.get(i, [])) or None for i in df.index]
    df["NR"] = [len(cr_nou.get(i, [])) for i in df.index]

    # --- Paraules clau i text
    log_kw = collections.Counter()
    for camp in ("DE", "ID", "KW_Merged"):
        if camp in df.columns:
            df[camp] = [norm_camp_kw(v, log_kw, camp, i) for i, v in zip(df.index, df[camp])]
    for camp in ("TI", "AB"):
        if camp in df.columns:
            df[camp] = df[camp].map(norm_text)

    assert len(df) == n_ini

    # --- Sortides
    nom = Path(args.excel).stem.replace("_CRIBADO", "") + "_NET.xlsx"
    df.to_excel(out / nom, index=False)

    obres = log_refs.groupby("obra_unificada").agg(
        cites=("document", "nunique"),
        variants_originals=("referencia_original", "nunique"),
        cites_des_de_WoS=("base", lambda s: (s == "WoS").sum()),
        cites_des_de_Scopus=("base", lambda s: (s == "Scopus").sum()),
    ).sort_values("cites", ascending=False).reset_index()
    kw = pd.DataFrame([{"camp": c, "abans": a, "despres": d, "aparicions": n}
                       for (c, a, d), n in log_kw.items()]).sort_values(["despres", "aparicions"], ascending=[True, False])
    origen = pd.Series(font_refs).value_counts()
    resum = pd.DataFrame([
        ("Documents", n_ini),
        ("Documents amb referències de WoS", int(origen.get("WoS (CR_raw)", 0))),
        ("Documents amb referències recuperades de Scopus CSV", int(origen.get("Scopus CSV", 0))),
        ("Documents sense referències", int(origen.get("sense referències", 0))),
        ("Referències processades", len(log_refs)),
        ("Referències descartades (ANONYMOUS)", descartades.get("ANONYMOUS", 0)),
        ("Referències descartades (sense autor o any)", descartades.get("sense autor/any", 0)),
        ("Obres citades diferents després d'unificar", log_refs["obra_unificada"].nunique()),
        ("Variants originals diferents abans d'unificar", log_refs["referencia_original"].nunique()),
        ("Canvis en autors", len(log_autors)),
        ("Variants de paraules clau unificades", len(kw)),
    ], columns=["concepte", "valor"])
    with pd.ExcelWriter(out / "registre_canvis.xlsx") as w:
        resum.to_excel(w, sheet_name="resum", index=False)
        obres.to_excel(w, sheet_name="obres_citades", index=False)
        log_refs.to_excel(w, sheet_name="referencies_detall", index=False)
        log_autors.to_excel(w, sheet_name="autors", index=False)
        kw.to_excel(w, sheet_name="paraules_clau", index=False)

    print(resum.to_string(index=False))
    print(f"\nFitxer net: {out / nom}\nRegistre:   {out / 'registre_canvis.xlsx'}")


if __name__ == "__main__":
    sys.exit(main())
