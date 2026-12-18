#!/usr/bin/env python3
"""
Finançament (camps FU / FX) del corpus Life Design (WoS + Scopus).

Versió 2: permet excloure documents del corpus (--exclou). El corpus net (NET_2) té 223
documents; se n'exclouen 17 (16 en idiomes que no es poden llegir i 1 meeting abstract)
i l'anàlisi es fa sobre els 206 restants.

Què fa:
  1. Recull els finançadors de tres fonts:
       - WoS: camp FU (finançador [codis d'ajut]) i FX (text d'agraïments) del fitxer bibliometrix.
       - Scopus: columnes "Funding Details" i "Funding Texts" de l'exportació CSV.
       - OpenAlex: finançadors i ajuts associats al DOI (fitxer JSON descarregat, o descàrrega
         directa amb --descarrega-openalex).
  2. Separa el nom del finançador dels codis d'ajut.
  3. Unifica els noms (FCT = Portuguese Foundation for Science and Technology = Fundação para
     a Ciência e a Tecnologia...) amb una taula d'equivalències explícita (FINANCADORS).
  4. Classifica cada finançador per país i tipus.
  5. Distingeix el finançament de la recerca del pagament de l'accés obert
     ("Open access funding provided by ...").
  6. Valida les entrades de Scopus i OpenAlex amb el text d'agraïments i descarta les que no
     s'hi sostenen (errors d'assignació automàtica de les bases de dades).

Ús:
  python financament_bibliometrix_2.py --excel ../dades/entrada/Bibliometrix-Export-File-2026-10-23_NET_2.xlsx
         --scopus ../dades/entrada/export_scopus.csv --openalex ../dades/entrada/openalex_funding_raw.json
         --exclou ../dades/excloure/excloure_idiomes.xlsx ../dades/excloure/excloure_tipus_document.xlsx
         --out ..

  --exclou accepta un o més Excel exportats de Bibliometrix amb els documents a treure.
  Els documents s'identifiquen pel camp SR (i, si no hi és, pel títol). El corpus filtrat
  es desa a dades/corpus_filtrat.xlsx i la llista d'exclosos a dades/documents_exclosos.xlsx.

Requisits: Python 3.9+, pandas, openpyxl.
"""

import argparse
import json
import re
import sys
import time
import unicodedata
import urllib.parse
import urllib.request
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------------------
# Taula de finançadors: nom unificat, país, tipus i patrons que el reconeixen.
# Els patrons s'apliquen sobre text en majúscules, sense accents ni puntuació.
# ---------------------------------------------------------------------------
A = "Agència pública de recerca"
B = "Agència pública de beques"
U = "Universitat"
R = "Administració regional"
M = "Ministeri / govern nacional"
F = "Fundació o entitat privada"
E = "Unió Europea"
C = "Agència de cooperació internacional"
X = "Error de la base de dades"

FINANCADORS = [
    # --- Entrades que les bases de dades assignen per error (es reconeixen abans que la resta)
    ("Fundació Catalana de Trasplantament", "Espanya", X, [r"FUNDACIO CATALANA DE TRASPLANTAMENT"]),
    ("Nuclear Fuel Cycle and Supply Chain", "-", X, [r"NUCLEAR FUEL CYCLE"]),
    ("Division of Graduate Education (NSF, EUA)", "EUA", X, [r"DIVISION OF GRADUATE EDUCATION"]),
    ("LG Display", "Corea del Sud", X, [r"\bLG DISPLAY\b"]),
    ("National Science Foundation, United Arab Emirates", "Emirats Àrabs Units", X,
     [r"NATIONAL SCIENCE FOUNDATION UNITED ARAB EMIRATES"]),
    # --- Finançadors reals
    ("Centro Studi Levi Cases (Univ. Padova)", "Itàlia", A, [r"LEVI CASES", r"ECONOMIA E TECNICA DELL ENERGIA"]),
    ("Fundação para a Ciência e a Tecnologia (FCT)", "Portugal", A,
     [r"FUNDACAO PARA A CIENCIA E A TECNOLOGIA", r"PORTUGUESE FOUNDATION FOR SCIENCE AND TECHNOLOGY", r"^FCT\b"]),
    ("Ministério da Ciência, Tecnologia e Ensino Superior (MCTES)", "Portugal", M,
     [r"\bMCTES\b", r"MINISTERIO DA CIENCIA"]),
    ("QREN – Quadro de Referência Estratégico Nacional (fons estructurals UE)", "Portugal", E, [r"\bQREN\b"]),
    ("Conselho Nacional de Desenvolvimento Científico e Tecnológico (CNPq)", "Brasil", A,
     [r"CONSELHO NACIONAL DE DESENVOLVIMENTO", r"\bCNPQ\b",
      r"NATIONAL COUNCIL FOR SCIENTIFIC AND TECHNOLOGICAL DEVELOPMENT"]),
    ("Coordenação de Aperfeiçoamento de Pessoal de Nível Superior (CAPES)", "Brasil", B,
     [r"COORDENA\w* DE APERF", r"APERFEICOAMENTO DE PESSOAL", r"\bCAPES\b"]),
    ("Universidade de São Paulo", "Brasil", U, [r"UNIVERSIDADE DE SAO PAULO", r"UNIVERSITY OF SAO PAULO"]),
    ("Swiss National Science Foundation (SNSF)", "Suïssa", A,
     [r"SCHWEIZERISCHER NATIONALFONDS", r"SWISS NATIONAL SCIENCE FOUNDATION", r"\bSNSF\b"]),
    ("Unió Europea – Fons Social Europeu", "Unió Europea", E,
     [r"EUROPEAN SOCIAL FUND", r"^EUROPEAN UNION\b", r"^EUROPEAN COMMISSION\b", r"\bESF\b"]),
    ("State Scholarships Foundation (IKY)", "Grècia", B, [r"STATE SCHOLARSHIPS FOUNDATION", r"\bIKY\b"]),
    ("Università degli Studi di Padova", "Itàlia", U,
     [r"UNIVERSITA DEGLI STUDI DI PADOVA", r"\bUNIPD\b", r"DIPARTIMENTO DI PSICOLOGIA GENERALE"]),
    ("Università di Catania", "Itàlia", U, [r"UNIVERSITA DI CATANIA", r"UNIVERSITY OF CATANIA"]),
    ("Ministry of Science and Technology (Taiwan)", "Taiwan", M, [r"MINISTRY OF SCIENCE AND TECHNOLOGY\s+(IN\s+)?TAIWAN"]),
    ("Simon K. Y. Lee Foundation", "Hong Kong", F, [r"SIMON K Y LEE FOUNDATION"]),
    ("Hong Kong Jockey Club Charities Trust", "Hong Kong", F, [r"HONG KONG JOCKEY CLUB"]),
    ("Beat Drugs Fund (Narcotics Division, Govern de Hong Kong)", "Hong Kong", M,
     [r"BEAT DRUGS FUND", r"NARCOTICS DIVISION"]),
    ("Govern provincial de Jiangsu (programes de recerca i educació)", "Xina", R,
     [r"JIANGSU", r"PRIORITY ACADEMIC PROGRAM DEVELOPMENT", r"\bPAPD\b"]),
    ("Govern provincial de Shandong (programes de recerca i educació)", "Xina", R, [r"SHANDONG"]),
    ("China Scholarship Council (CSC)", "Xina", B, [r"CHINA SCHOLARSHIP COUNCIL"]),
    ("National Social Science Foundation of China (NPOPSS)", "Xina", A,
     [r"NATIONAL SOCIAL SCIENCE FOUNDATION OF CHINA", r"NATIONAL OFFICE FOR PHILOSOPHY AND SOCIAL SCIENCES",
      r"\bNPOPSS\b"]),
    ("University of Pretoria", "Sud-àfrica", U, [r"UNIVERSITY OF PRETORIA"]),
    ("National Research Foundation (NRF, Sud-àfrica)", "Sud-àfrica", A, [r"NATIONAL RESEARCH FOUNDATION", r"\bNRF\b"]),
    ("University of South-Eastern Norway (USN)", "Noruega", U,
     [r"UNIVERSITY OF SOUTH EASTERN NORWAY", r"UNIVERSITETET I S\w* NORGE"]),
    ("Graduate Careers Australia", "Austràlia", F, [r"GRADUATE CAREERS AUSTRALIA"]),
    ("Australian Agency for International Development (AusAID)", "Austràlia", C,
     [r"AUSTRALIAN AGENCY FOR INTERNATIONAL DEVELOPMENT", r"\bAUSAID\b"]),
    ("Griffith University", "Austràlia", U, [r"GRIFFITH UNIVERSITY"]),
    ("Tel Aviv University", "Israel", U, [r"TEL AVIV UNIVERSITY"]),
    ("Scientific and Technological Research Council of Türkiye (TÜBİTAK)", "Turquia", A,
     [r"\bTUBITAK\b", r"SCIENTIFIC AND TECHNOLOGICAL RESEARCH COUNCIL OF TURK"]),
    ("Dokuz Eylül Üniversitesi", "Turquia", U, [r"DOKUZ EYLUL"]),
    ("Swedish International Development Cooperation Agency (Sida)", "Suècia", C,
     [r"SWEDISH AGENCY FOR INTERNATIONAL DEVELOPMENT", r"SWEDISH INTERNATIONAL DEVELOPMENT", r"\bSIDA\b"]),
]

# Entrades amb error evident que no es poden validar amb cap text d'agraïments.
ERRORS = {
    "LG Display": "Empresa d'electrònica sense relació amb un article de psicologia sud-africà; el document no té text d'agraïments.",
    "National Science Foundation, United Arab Emirates": "Cap autor vinculat als Emirats; probablement una confusió d'OpenAlex amb la NRF sud-africana.",
    "Division of Graduate Education (NSF, EUA)": "OpenAlex confon el programa xinès 'Shandong Graduate Education...' amb una divisió de la NSF dels EUA.",
    "Nuclear Fuel Cycle and Supply Chain": "OpenAlex assigna a aquest nom un ajut de la FCT (PTDC/PSI-PCL/121525/2010).",
    "Fundació Catalana de Trasplantament": "Scopus resol malament la sigla FCT, que en aquest document és la Fundação para a Ciência e a Tecnologia.",
    "Universidade de São Paulo": "El text d'agraïments esmenta la universitat com a lloc on es va fer l'estudi, no com a finançador.",
}

# Finançadors que apareixen al text d'agraïments però no a cap camp estructurat.
ADDICIONS_MANUALS = [
    # (fragment del títol, finançador, ajut, motiu)
    ("SKILLED COUNSELING IN ENHANCING EARLY AND EXCLUSIVE BREASTFEEDING",
     "Swedish International Development Cooperation Agency (Sida)", "",
     "El text d'agraïments de Scopus diu que l'estudi es va finançar amb un ajut de SIDA; Scopus hi assigna AusAID."),
]

INFO = {nom: (pais, tipus) for nom, pais, tipus, _ in FINANCADORS}
PATRONS = [(nom, [re.compile(p) for p in pats]) for nom, _, _, pats in FINANCADORS]


# ---------------------------------------------------------------------------
# Utilitats
# ---------------------------------------------------------------------------

def norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().upper()
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def norm_titol(s) -> str:
    return re.sub(r"[^a-z0-9]", "", norm(s).lower())


def identifica(nom_brut: str):
    """Retorna la llista de finançadors unificats que reconeix en un nom."""
    t = norm(nom_brut)
    trobats = []
    for nom, pats in PATRONS:
        if any(p.search(t) for p in pats):
            if INFO[nom][1] == X:          # un error reconegut és exclusiu
                return [nom]
            if nom not in trobats:
                trobats.append(nom)
    return trobats


def apareix(nom: str, text_norm: str) -> bool:
    pats = dict(PATRONS)[nom]
    return any(p.search(text_norm) for p in pats) or norm(nom) in text_norm


def segments_acces_obert(text: str):
    """Frases del tipus 'Open access funding provided by ...'."""
    if not isinstance(text, str):
        return []
    return re.findall(r"OPEN ACCESS FUNDING[^.]*", text.upper())


# ---------------------------------------------------------------------------
# Lectura de fonts
# ---------------------------------------------------------------------------

def entrades_wos(fu: str):
    """'FCT [UID/1, UID/2]; CNPQ [3]' -> [('FCT', ['UID/1','UID/2']), ('CNPQ', ['3'])]"""
    out = []
    if not isinstance(fu, str):
        return out
    for part in re.split(r";(?![^\[]*\])", fu):
        part = part.strip()
        if not part:
            continue
        m = re.match(r"^(.*?)\s*\[(.*)\]\s*$", part)
        nom, ajuts = (m.group(1), [a.strip() for a in m.group(2).split(",")]) if m else (part, [])
        out.append((nom, [a.replace("\\", "") for a in ajuts if a]))
    return out


def entrades_scopus(fd: str):
    """'Fundação ..., FCT, (UID/ECO/04007/2019); Universidade de São Paulo, USP' """
    out = []
    if not isinstance(fd, str):
        return out
    for part in fd.split(";"):
        part = part.strip()
        if not part:
            continue
        m = re.search(r"\(([^()]*)\)\s*$", part)
        ajuts = [a.strip() for a in m.group(1).split(",")] if m else []
        sense = part[: m.start()].strip().rstrip(",") if m else part
        nom = sense.split(",")[0].strip()       # el primer segment és el nom de l'entitat
        out.append((nom, ajuts))
    return out


def descarrega_openalex(dois, desti: Path):
    """Consulta OpenAlex per lots de 40 DOI. Cal connexió a internet."""
    res = {}
    for i in range(0, len(dois), 40):
        lot = dois[i:i + 40]
        filtre = "|".join("https://doi.org/" + d for d in lot)
        url = "https://api.openalex.org/works?per-page=50&filter=doi:" + urllib.parse.quote(filtre, safe=":/|")
        with urllib.request.urlopen(url, timeout=60) as r:
            j = json.load(r)
        for w in j.get("results", []):
            doi = (w.get("doi") or "").replace("https://doi.org/", "").lower()
            f = [x.get("display_name") for x in (w.get("funders") or [])]
            f += [g.get("funder_display_name") for g in (w.get("grants") or [])]
            a = [[x.get("funder_display_name") or (x.get("funder") or {}).get("display_name"),
                  x.get("funder_award_id") or x.get("award_id")] for x in (w.get("awards") or [])]
            a += [[g.get("funder_display_name"), g.get("award_id")] for g in (w.get("grants") or [])]
            f = [x for x in dict.fromkeys(f) if x]
            if f or a:
                res[doi] = {"f": f, "a": a}
        time.sleep(1)
    desti.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    return res


# ---------------------------------------------------------------------------
# Principal
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--excel", required=True, help="Fitxer bibliometrix net (NET_2)")
    ap.add_argument("--scopus", required=True, help="Exportació CSV de Scopus")
    ap.add_argument("--openalex", help="JSON amb els finançadors d'OpenAlex")
    ap.add_argument("--descarrega-openalex", action="store_true",
                    help="Torna a consultar OpenAlex i desa el JSON a --openalex")
    ap.add_argument("--exclou", nargs="*", default=[],
                    help="Excel(s) de Bibliometrix amb documents a excloure del corpus")
    ap.add_argument("--out", default=".", help="Carpeta arrel de sortida (s'hi creen dades/ i resultats/)")
    args = ap.parse_args()

    out = Path(args.out)
    (out / "dades").mkdir(parents=True, exist_ok=True)
    (out / "resultats").mkdir(parents=True, exist_ok=True)

    df = pd.read_excel(args.excel)
    n_inicial = len(df)

    # --- Exclusió de documents (idiomes descartats, tipus de document no adequat...)
    exclosos = []
    for f in args.exclou:
        e = pd.read_excel(f)
        e["_fitxer"] = Path(f).name
        exclosos.append(e)
    if exclosos:
        ex = pd.concat(exclosos, ignore_index=True)
        tit_ex = {norm_titol(t) for t in ex["TI"]}
        mask = df["SR"].isin(ex["SR"]) | df["TI"].map(norm_titol).isin(tit_ex)
        no_trobats = ex[~(ex["SR"].isin(df["SR"]) | ex["TI"].map(norm_titol).isin(set(df["TI"].map(norm_titol))))]
        if len(no_trobats):
            print("ATENCIÓ: documents a excloure que no són al corpus:\n",
                  no_trobats[["SR", "TI"]].to_string(index=False))
        llista = df.loc[mask, ["SR", "TI", "PY", "DT", "LA", "DI", "DB_Original"]].copy()
        llista["fitxer_exclusio"] = llista["SR"].map(dict(zip(ex["SR"], ex["_fitxer"])))
        llista["motiu"] = llista["fitxer_exclusio"].map(
            lambda f: "Idioma descartat" if "idiom" in str(f).lower()
            else ("Tipus de document no adequat" if "tipus" in str(f).lower() else ""))
        llista.columns = ["SR", "titol", "any", "tipus_document", "idioma", "DOI", "base_origen",
                          "fitxer_exclusio", "motiu"]
        llista.to_excel(out / "dades" / "documents_exclosos.xlsx", index=False)
        df = df[~mask].reset_index(drop=True)
        df.to_excel(out / "dades" / "corpus_filtrat.xlsx", index=False)
        print(f"Corpus: {n_inicial} documents; exclosos: {int(mask.sum())}; analitzats: {len(df)}\n")
    sc = pd.read_csv(args.scopus, encoding="utf-8-sig")
    df["_doi"] = df["DI"].astype(str).str.strip().str.lower().where(df["DI"].notna(), None)

    if args.descarrega_openalex:
        oa = descarrega_openalex(sorted(d for d in df["_doi"].dropna().unique()), Path(args.openalex))
    elif args.openalex and Path(args.openalex).exists():
        oa = json.loads(Path(args.openalex).read_text(encoding="utf-8"))
    else:
        oa = {}

    sc_doi = {str(d).lower(): r for d, r in zip(sc["DOI"], sc.to_dict("records")) if isinstance(d, str)}
    sc_tit = {norm_titol(t): r for t, r in zip(sc["Title"], sc.to_dict("records"))}

    files = []        # una fila per document i entrada de finançament
    for i, d in df.iterrows():
        rs = sc_doi.get(d["_doi"]) if d["_doi"] else None
        rs = rs or sc_tit.get(norm_titol(d["TI"]))
        text_fx = d["FX"] if isinstance(d.get("FX"), str) else ""
        text_sc = rs["Funding Texts"] if rs is not None and isinstance(rs.get("Funding Texts"), str) else ""
        text = " ".join([text_fx, text_sc]).strip()
        text_n = norm(text)
        oa_segs = segments_acces_obert(text_fx) + segments_acces_obert(text_sc)
        oa_n = norm(" ".join(oa_segs))
        resta_n = norm(re.sub(r"OPEN ACCESS FUNDING[^.]*", " ", text.upper()))

        brut = []   # (font, nom_original, ajuts)
        brut += [("WoS", n, a) for n, a in entrades_wos(d.get("FU"))]
        if rs is not None:
            brut += [("Scopus", n, a) for n, a in entrades_scopus(rs.get("Funding Details"))]
        o = oa.get(d["_doi"]) if d["_doi"] else None
        if o:
            ajuts_oa = {}
            for f_, a_ in o.get("a", []):
                if f_ and a_:
                    ajuts_oa.setdefault(f_, []).append(str(a_))
            for f_ in dict.fromkeys(list(o.get("f", [])) + list(ajuts_oa)):
                brut.append(("OpenAlex", f_, ajuts_oa.get(f_, [])))
        for frag, nom, ajut, motiu in ADDICIONS_MANUALS:
            if frag in norm(d["TI"]):
                brut.append(("Text d'agraïments (manual)", nom, [ajut] if ajut else []))

        for font, nom_orig, ajuts in brut:
            noms = identifica(nom_orig)
            if not noms:
                noms = ["(sense classificar) " + nom_orig]
            for nom in noms:
                files.append({"_i": i, "font": font, "nom_original": nom_orig, "financador": nom,
                              "ajuts": ajuts, "_text": bool(text), "_text_n": text_n,
                              "_oa_n": oa_n, "_resta_n": resta_n, "_crui": "CRUI" in norm(nom_orig)})

    llarg = pd.DataFrame(files)

    # --- Agregació per document i finançador, validació i rol
    reg = []
    for (i, nom), g in llarg.groupby(["_i", "financador"], sort=False):
        d = df.loc[i]
        fonts = sorted(set(g["font"]))
        ajuts = sorted({a for l in g["ajuts"] for a in l if a})
        r0 = g.iloc[0]
        pais, tipus = INFO.get(nom, ("?", "?"))
        al_text = r0["_text"] and apareix(nom, r0["_text_n"]) if nom in INFO else False

        if nom in ERRORS:
            estat, motiu = "descartat", ERRORS[nom]
        elif nom.startswith("(sense classificar)"):
            estat, motiu = "a revisar", "Nom no reconegut per la taula de finançadors."
        elif "WoS" in fonts or "Text d'agraïments (manual)" in fonts:
            estat, motiu = "acceptat", "Extret per WoS del text d'agraïments." if "WoS" in fonts else \
                [m for f, n, a, m in ADDICIONS_MANUALS if n == nom][0]
        elif al_text:
            estat, motiu = "acceptat", "Confirmat pel text d'agraïments."
        elif len(fonts) > 1:
            estat, motiu = "acceptat", "Coincideixen dues bases de dades."
        elif not r0["_text"]:
            estat, motiu = "acceptat (a verificar)", f"Només a {fonts[0]} i el document no té text d'agraïments."
        else:
            estat, motiu = "descartat", "No apareix al text d'agraïments del document."

        rol = "recerca"
        if r0["_crui"] or (nom in INFO and r0["_oa_n"] and apareix(nom, r0["_oa_n"])
                           and not apareix(nom, r0["_resta_n"])):
            rol = "accés obert (pagament de publicació)"

        reg.append({
            "SR": d["SR"], "titol": d["TI"], "any": d["PY"], "tipus_document": d["DT"],
            "DOI": d["DI"], "base_origen": d.get("DB_Original"), "citacions": d["TC"],
            "financador": nom, "pais": pais, "tipus_financador": tipus, "rol": rol,
            "ajuts": "; ".join(ajuts), "fonts": " + ".join(fonts),
            "noms_originals": " | ".join(sorted(set(g["nom_original"]))),
            "estat": estat, "motiu": motiu,
        })
    fin = pd.DataFrame(reg)

    acc = fin[fin["estat"].str.startswith("acceptat")]
    rec = acc[acc["rol"] == "recerca"]

    # --- Taula per document (tots els del corpus analitzat)
    docs = df[["SR", "TI", "PY", "DT", "DI", "DB_Original", "TC"]].copy()
    docs.columns = ["SR", "titol", "any", "tipus_document", "DOI", "base_origen", "citacions"]
    def estat_doc(sr):
        if (rec["SR"] == sr).any():
            return "Finançament de recerca"
        if (acc["SR"] == sr).any():
            return "Només pagament d'accés obert"
        return "Sense informació de finançament"
    docs["estat_financament"] = docs["SR"].map(estat_doc)
    docs["financadors"] = docs["SR"].map(lambda s: "; ".join(rec.loc[rec["SR"] == s, "financador"]))
    docs["paisos_financadors"] = docs["SR"].map(lambda s: "; ".join(dict.fromkeys(rec.loc[rec["SR"] == s, "pais"])))
    docs["a_verificar"] = docs["SR"].map(lambda s: bool((acc.loc[acc["SR"] == s, "estat"] == "acceptat (a verificar)").any()))
    docs["font_WoS"] = docs["SR"].map(lambda s: bool(fin.loc[fin["SR"] == s, "fonts"].str.contains("WoS").any()))
    docs["font_Scopus"] = docs["SR"].map(lambda s: bool(fin.loc[fin["SR"] == s, "fonts"].str.contains("Scopus").any()))
    docs["font_OpenAlex"] = docs["SR"].map(lambda s: bool(fin.loc[fin["SR"] == s, "fonts"].str.contains("OpenAlex").any()))

    # --- Resultats
    n = len(docs)
    fin_docs = docs[docs["estat_financament"] == "Finançament de recerca"]
    def pct(x): return round(100 * x / n, 1)
    nomes_wos = rec[rec["fonts"].str.contains("WoS")]["SR"].nunique()
    resum = pd.DataFrame([
        ("Documents del corpus inicial", n_inicial, ""),
        ("Documents exclosos (idioma / tipus de document)", n_inicial - n, ""),
        ("Documents analitzats", n, ""),
        ("Amb finançament de recerca", len(fin_docs), pct(len(fin_docs))),
        ("  ...dels quals, amb alguna entrada a verificar", int(fin_docs["a_verificar"].sum()), ""),
        ("Només pagament d'accés obert", int((docs["estat_financament"] == "Només pagament d'accés obert").sum()), ""),
        ("Sense informació de finançament", int((docs["estat_financament"] == "Sense informació de finançament").sum()), ""),
        ("Documents amb finançament de recerca segons WoS", nomes_wos, ""),
        ("Documents afegits per Scopus o OpenAlex", len(fin_docs) - nomes_wos, ""),
        ("Finançadors diferents (recerca)", rec["financador"].nunique(), ""),
        ("Països diferents", rec["pais"].nunique(), ""),
        ("Entrades descartades", int((fin["estat"] == "descartat").sum()), ""),
    ], columns=["concepte", "valor", "%"])

    per_fin = (rec.groupby(["financador", "pais", "tipus_financador"])
               .agg(documents=("SR", "nunique"), ajuts=("ajuts", lambda s: "; ".join(x for x in s if x)))
               .reset_index().sort_values(["documents", "financador"], ascending=[False, True]))
    per_pais = (rec.groupby("pais").agg(documents=("SR", "nunique"), financadors=("financador", "nunique"))
                .reset_index().sort_values("documents", ascending=False))
    per_tipus = (rec.groupby("tipus_financador").agg(documents=("SR", "nunique"), financadors=("financador", "nunique"))
                 .reset_index().sort_values("documents", ascending=False))
    bins = [0, 2009, 2014, 2019, 2100]
    lab = ["2004-2009", "2010-2014", "2015-2019", "2020-2026"]
    docs["periode"] = pd.cut(docs["any"], bins=bins, labels=lab)
    per_periode = docs.groupby("periode", observed=False).agg(
        documents=("SR", "size"),
        amb_financament=("estat_financament", lambda s: (s == "Finançament de recerca").sum())).reset_index()
    per_periode["%"] = (100 * per_periode["amb_financament"] / per_periode["documents"]).round(1)
    docs["tipus_simple"] = docs["tipus_document"].astype(str).map(
        lambda t: "Article / revisió" if t.startswith(("ARTICLE", "REVIEW")) and "BOOK" not in t
        else ("Llibre / capítol" if "BOOK" in t else "Altres"))
    per_tipus_doc = docs.groupby("tipus_simple").agg(
        documents=("SR", "size"),
        amb_financament=("estat_financament", lambda s: (s == "Finançament de recerca").sum())).reset_index()
    per_tipus_doc["%"] = (100 * per_tipus_doc["amb_financament"] / per_tipus_doc["documents"]).round(1)
    art = docs[docs["tipus_simple"] == "Article / revisió"].copy()
    art["financat"] = art["estat_financament"].eq("Finançament de recerca").map({True: "Sí", False: "No"})
    art["citacions_per_any"] = art["citacions"] / (2026 - art["any"] + 1)
    citacions = art.groupby("financat").agg(
        documents=("citacions", "size"), any_mitja=("any", "mean"),
        citacions_mitjana=("citacions", "mean"), citacions_mediana=("citacions", "median"),
        citacions_any_mitjana=("citacions_per_any", "mean"),
        citacions_any_mediana=("citacions_per_any", "median")).round(1).reset_index()
    descartades = fin[fin["estat"] == "descartat"][["SR", "titol", "financador", "fonts", "noms_originals", "motiu"]]
    equivalencies = (llarg.groupby(["nom_original", "financador", "font"]).size().reset_index(name="aparicions")
                     .sort_values(["financador", "nom_original"]))

    # --- Escriptura
    fin.to_excel(out / "dades" / "financament_document_financador.xlsx", index=False)
    fin.to_csv(out / "dades" / "financament_document_financador.csv", index=False, encoding="utf-8-sig")
    docs.drop(columns=["periode", "tipus_simple"]).to_excel(out / "dades" / "financament_per_document.xlsx", index=False)
    with pd.ExcelWriter(out / "resultats" / "resultats_financament.xlsx") as w:
        resum.to_excel(w, sheet_name="resum", index=False)
        per_fin.to_excel(w, sheet_name="per_financador", index=False)
        per_pais.to_excel(w, sheet_name="per_pais", index=False)
        per_tipus.to_excel(w, sheet_name="per_tipus_financador", index=False)
        per_periode.to_excel(w, sheet_name="per_periode", index=False)
        per_tipus_doc.to_excel(w, sheet_name="per_tipus_document", index=False)
        citacions.to_excel(w, sheet_name="citacions_articles", index=False)
        descartades.to_excel(w, sheet_name="entrades_descartades", index=False)
        equivalencies.to_excel(w, sheet_name="equivalencies_noms", index=False)

    print(resum.to_string(index=False))
    no_cl = fin[fin["estat"] == "a revisar"]
    if len(no_cl):
        print("\nATENCIÓ: noms no reconeguts:\n", no_cl[["SR", "noms_originals"]].to_string(index=False))


if __name__ == "__main__":
    sys.exit(main())
