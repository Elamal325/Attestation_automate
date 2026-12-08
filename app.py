"""
Générateur d'attestations de participation à un jury de soutenance.

Lancer :  python app.py   puis ouvrir http://127.0.0.1:5000

Fichiers utilisés
  data/jury_soutenances.xlsx   : une ligne par membre de jury et par soutenance
  modele_attestation.docx      : modèle Word (modifiable : en-tête, texte, police...)
                                 Les jetons {{...}} sont remplacés à la génération.
"""
import copy
import io
import re
import unicodedata
import zipfile
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.run import Run
from flask import Flask, abort, render_template, request, send_file, url_for

BASE = Path(__file__).resolve().parent
DATA_FILE = BASE / "data" / "jury_soutenances.xlsx"
TEMPLATE_FILE = BASE / "modele_attestation.docx"
HISTORY_TEMPLATE_FILE = BASE / "modele_historique.docx"  # attestation « toutes les soutenances d'un membre »
MAX_RESULTS = 40  # nombre maximal de soutenances affichées

# --------------------------------------------------------------------------
# PARAMÈTRES À VALIDER
# --------------------------------------------------------------------------
# Les codes de fonction de l'ancienne base ne sont pas documentés : cette
# correspondance est une interprétation. Elle ne fait que présélectionner la
# qualité dans l'interface ; vous pouvez la changer pour chaque attestation.
DEFAULT_ROLE_BY_CODE = {
    "1 P": "président",
    "1 RP": "président et rapporteur",
    "3 R": "rapporteur",
    "3 RM": "rapporteur",
    "4 M": "membre",
    "5 I": "invité",
    "21E": "directeur de thèse",
    "22E": "co-encadrant",
    "23E": "co-encadrant",
    "24E": "co-encadrant",
    "2 E": "co-encadrant",
}
FALLBACK_ROLE = "membre"

# qualité -> (masculin, féminin)
ROLES = {
    "rapporteur": ("rapporteur", "rapporteure"),
    "président": ("président", "présidente"),
    "président et rapporteur": ("président et rapporteur", "présidente et rapporteure"),
    "membre": ("membre", "membre"),
    "examinateur": ("examinateur", "examinatrice"),
    "invité": ("invité", "invitée"),
    "directeur de thèse": ("directeur de thèse", "directrice de thèse"),
    "co-encadrant": ("co-encadrant", "co-encadrante"),
}

# type de diplôme -> (préposition + article, libellé en gras)
TYPE_PHRASE = {
    "DCED": ("de ", "doctorat"),
    "DUFR": ("de ", "doctorat"),
    "DE": ("de ", "doctorat d'État"),
    "DES": ("de ", "diplôme d'études supérieures"),
    "HU": ("d'", "habilitation universitaire"),
}
MOIS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet",
        "août", "septembre", "octobre", "novembre", "décembre"]

app = Flask(__name__)


# --------------------------------------------------------------------------
# Données
# --------------------------------------------------------------------------
def norm(s):
    """Minuscules, sans accents ni ponctuation (pour la recherche)."""
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", " ", s.lower()).strip()


_cache = {"mtime": None, "df": None}


def get_data():
    """Charge le fichier Excel (rechargé automatiquement s'il est modifié)."""
    mtime = DATA_FILE.stat().st_mtime
    if _cache["mtime"] != mtime:
        df = pd.read_excel(DATA_FILE, dtype=str).fillna("")
        d = pd.to_datetime(df["Date de soutenance"], errors="coerce")  # AAAA-MM-JJ (Excel)
        miss = d.isna() & (df["Date de soutenance"] != "")
        if miss.any():  # JJ/MM/AAAA saisi comme texte
            d[miss] = pd.to_datetime(df.loc[miss, "Date de soutenance"], errors="coerce", dayfirst=True)
        df["Date de soutenance"] = d
        df["_doc"] = (df["Doctorant - Nom"] + " " + df["Doctorant - Prénom"] + " " + df["CNE"]).map(norm)
        df["_mem"] = (df["Membre - Nom"] + " " + df["Membre - Prénom"]).map(norm)
        df["_sid"] = df["CNE"] + "|" + df["Type de doctorat"]
        df["_annee"] = df["Date de soutenance"].dt.year
        _cache.update(mtime=mtime, df=df.reset_index(drop=True))
    return _cache["df"]


def default_role(code):
    return DEFAULT_ROLE_BY_CODE.get(code.strip(), FALLBACK_ROLE)


# --------------------------------------------------------------------------
# Mise en forme du texte
# --------------------------------------------------------------------------
def civilite(sexe):
    return "Madame" if sexe.strip().upper() == "F" else "Monsieur"


def full_name(nom, prenom):
    return f"{nom.strip()} {prenom.strip()}".strip()


def date_fr(ts):
    return f"{ts.day if ts.day > 1 else '1er'} {MOIS[ts.month - 1]} {ts.year}"


def parse_title(raw):
    """Transforme le balisage RTF de l'ancienne base ({\\i ...}, {\\sub ...},
    {\\super ...}) en segments (texte, italique, indice, exposant)."""
    raw = raw.replace("\\par", " ").replace("'", "’")
    segs, stack, buf, i = [], [dict()], "", 0

    def flush():
        nonlocal buf
        if buf:
            st = stack[-1]
            segs.append((buf, st.get("i", False), st.get("sub", False), st.get("sup", False)))
            buf = ""

    while i < len(raw):
        c = raw[i]
        if c == "{":
            flush()
            st = dict(stack[-1])
            m = re.match(r"\\([a-z]+)\d*\s?", raw[i + 1:])
            if m:
                cmd = m.group(1)
                if cmd in ("i", "it"):
                    st["i"] = True
                elif cmd in ("sub", "dn"):
                    st["sub"] = True
                elif cmd in ("super", "up"):
                    st["sup"] = True
                i += 1 + m.end()
            else:
                i += 1
            stack.append(st)
            continue
        if c == "}":
            flush()
            if len(stack) > 1:
                stack.pop()
            i += 1
            continue
        buf += c
        i += 1
    flush()
    return segs


# --------------------------------------------------------------------------
# Génération du document Word
# --------------------------------------------------------------------------
TOKEN = re.compile(r"(\{\{[A-Z_]+\}\})")


def token_pieces(token, row, role, extra=None):
    """Renvoie la liste de (texte, gras, italique, indice, exposant) d'un jeton."""
    fem_member = row["Membre - Sexe"].strip().upper() == "F"
    if extra and token in extra:
        return [(extra[token], True, False, False, False)]
    if token == "CIVILITE_MEMBRE":
        return [(civilite(row["Membre - Sexe"]), False, False, False, False)]
    if token == "MEMBRE":
        return [(full_name(row["Membre - Nom"], row["Membre - Prénom"]), True, False, False, False)]
    if token == "QUALITE":
        masc, fem = ROLES.get(role, (role, role))
        return [(fem if fem_member else masc, True, False, False, False)]
    if token == "TYPE":
        prep, label = TYPE_PHRASE.get(row["Type de doctorat"], ("de ", "doctorat"))
        return [(prep, False, False, False, False), (label, True, False, False, False)]
    if token == "CIVILITE_DOCTORANT":
        return [("de " + civilite(row["Doctorant - Sexe"]), False, False, False, False)]
    if token == "DOCTORANT":
        return [(full_name(row["Doctorant - Nom"], row["Doctorant - Prénom"]), False, False, False, False)]
    if token == "DATE":
        return [(date_fr(row["Date de soutenance"]), True, False, False, False)]
    if token == "TITRE":
        titre = row["Titre"].strip() or "[titre non renseigné]"
        out = [("« ", False, False, False, False)]
        out += [(t, False, i, sb, sp) for (t, i, sb, sp) in parse_title(titre)]
        out.append((" »", False, False, False, False))
        return out
    return [(token, False, False, False, False)]  # jeton inconnu : laissé tel quel


def fill_paragraph(par, row, role, extra=None):
    if "{{" not in par.text:
        return
    runs = par.runs
    if not runs:
        return
    proto = copy.deepcopy(runs[0]._r)
    full = par.text
    for r in runs:
        r._r.getparent().remove(r._r)
    for part in TOKEN.split(full):
        if not part:
            continue
        if TOKEN.fullmatch(part):
            pieces = token_pieces(part[2:-2], row, role, extra)
        else:
            pieces = [(part, False, False, False, False)]
        for text, bold, ital, sub, sup in pieces:
            r = copy.deepcopy(proto)
            par._p.append(r)
            run = Run(r, par)
            run.text = text
            run.bold = bool(bold)  # False explicite : annule un éventuel style « gras » du modèle
            run.italic = True if ital else None
            if sub:
                run.font.subscript = True
            if sup:
                run.font.superscript = True


def build_docx(row, role):
    doc = Document(TEMPLATE_FILE)
    containers = [doc]
    for s in doc.sections:
        containers += [s.header, s.footer]
    for c in containers:
        for p in c.paragraphs:
            fill_paragraph(p, row, role)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# --------------------------------------------------------------------------
# Attestation « historique » : toutes les soutenances d'un membre dans un seul document
# --------------------------------------------------------------------------
TYPE_LABEL = {"DCED": "Doctorat", "DUFR": "Doctorat", "DE": "Doctorat d'État",
              "DES": "Diplôme d'études supérieures", "HU": "Habilitation universitaire"}
# (en-tête, largeur en cm) — total ≈ 16 cm, la largeur utile d'une page A4 avec marges de 2,5 cm
HISTORY_COLUMNS = [("N°", 0.9), ("Date", 2.1), ("Doctorant", 3.2), ("Type", 2.4), ("Titre", 5.2), ("Qualité", 2.2)]


def _cell_borders(tbl):
    pr = tbl._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4"); e.set(qn("w:space"), "0"); e.set(qn("w:color"), "808080")
        borders.append(e)
    pr.append(borders)


def _write_cell(cell, pieces, size=9, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
    par = cell.paragraphs[0]
    par.alignment = align
    par.paragraph_format.space_before = Pt(2)
    par.paragraph_format.space_after = Pt(2)
    for text, ital, sub, sup in pieces:
        run = par.add_run(text)
        run.font.size = Pt(size)
        run.bold = bold
        run.italic = True if ital else None
        if sub:
            run.font.subscript = True
        if sup:
            run.font.superscript = True


def build_history_table(doc, rows, roles):
    """Tableau des soutenances (une ligne par participation, ordre chronologique)."""
    tbl = doc.add_table(rows=1, cols=len(HISTORY_COLUMNS))
    tbl.autofit = False
    for i, (_, w) in enumerate(HISTORY_COLUMNS):  # largeurs de colonnes (grille du tableau)
        tbl.columns[i].width = Cm(w)
    _cell_borders(tbl)
    for i, (head, w) in enumerate(HISTORY_COLUMNS):
        c = tbl.rows[0].cells[i]
        c.width = Cm(w)
        _write_cell(c, [(head, False, False, False)], bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), "D9D9D9")
        c._tc.get_or_add_tcPr().append(shd)
    trpr = tbl.rows[0]._tr.get_or_add_trPr()  # l'en-tête se répète sur chaque page
    trpr.append(OxmlElement("w:tblHeader"))
    for n, (idx, r) in enumerate(rows.iterrows(), 1):
        cells = tbl.add_row().cells
        tbl.rows[-1]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        d = r["Date de soutenance"]
        titre = r["Titre"].strip()
        values = [
            [(str(n), False, False, False)],
            [(d.strftime("%d/%m/%Y") if pd.notna(d) else "", False, False, False)],
            [(full_name(r["Doctorant - Nom"], r["Doctorant - Prénom"]), False, False, False)],
            [(TYPE_LABEL.get(r["Type de doctorat"], r["Type de doctorat"]), False, False, False)],
            [(t, i, sb, sp) for (t, i, sb, sp) in parse_title(titre)] if titre else [("[titre non renseigné]", False, False, False)],
            [(role_label(r, roles.get(idx)), False, False, False)],
        ]
        for i, pieces in enumerate(values):
            cells[i].width = Cm(HISTORY_COLUMNS[i][1])
            _write_cell(cells[i], pieces, align=WD_ALIGN_PARAGRAPH.CENTER if i in (0, 1) else WD_ALIGN_PARAGRAPH.LEFT)
    return tbl


def build_history_docx(rows, roles):
    """rows : lignes du membre (déjà filtrées/triées) ; roles : {id de ligne: qualité}."""
    first = rows.iloc[0]
    n = len(rows)
    extra = {"NB_SOUTENANCES": f"{n} soutenance{'s' if n > 1 else ''}"}
    doc = Document(HISTORY_TEMPLATE_FILE)
    containers = [doc]
    for s in doc.sections:
        containers += [s.header, s.footer]
    for c in containers:
        for p in c.paragraphs:
            if "{{LISTE_SOUTENANCES}}" not in p.text:
                fill_paragraph(p, first, "membre", extra)
    for p in doc.paragraphs:
        if "{{LISTE_SOUTENANCES}}" in p.text:
            tbl = build_history_table(doc, rows, roles)
            p._p.addnext(tbl._tbl)
            p._p.getparent().remove(p._p)
            break
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def ascii_slug(s):
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")


def file_name(row):
    return "Attestation_{}_{}.docx".format(
        ascii_slug(row["Membre - Nom"]), ascii_slug(row["Doctorant - Nom"]))



# --------------------------------------------------------------------------
# Historique d'un membre de jury
# --------------------------------------------------------------------------
def member_rows(key):
    """Toutes les lignes (participations) d'un membre, de la plus récente à la plus ancienne.
    Le membre est identifié par son nom + prénom normalisés (la base n'a pas d'identifiant)."""
    df = get_data()
    rows = df[df["_mem"] == key]
    return rows.sort_values("Date de soutenance", ascending=False, na_position="last")


def role_label(row, role=None):
    masc, fem = ROLES.get(role or default_role(row["Code fonction"]), (FALLBACK_ROLE,) * 2)
    return fem if row["Membre - Sexe"].strip().upper() == "F" else masc


def history_entries(rows):
    out = []
    for idx, r in rows.iterrows():
        d = r["Date de soutenance"]
        out.append({
            "id": idx, "sid": r["_sid"],
            "date": d.strftime("%d/%m/%Y") if pd.notna(d) else "",
            "annee": int(d.year) if pd.notna(d) else "",
            "doctorant": f"{full_name(r['Doctorant - Nom'], r['Doctorant - Prénom'])}",
            "cne": r["CNE"], "type": r["Type de doctorat"],
            "titre": " ".join(t for t, *_ in parse_title(r["Titre"])) or "(titre non renseigné)",
            "code": r["Code fonction"], "role": default_role(r["Code fonction"]),
            "role_label": role_label(r), "etab": r["Membre - Établissement"], "grade": r["Membre - Grade"],
            "known_code": r["Code fonction"].strip() in DEFAULT_ROLE_BY_CODE,
        })
    return out

# --------------------------------------------------------------------------
# Routes
# --------------------------------------------------------------------------
@app.route("/")
def index():
    df = get_data()
    q = request.args.get("q", "").strip()
    mode = request.args.get("mode", "tous")
    annee = request.args.get("annee", "")
    groups, total = [], 0
    if q:
        tokens = norm(q).split()
        col = {"doctorant": df["_doc"], "membre": df["_mem"]}.get(mode, df["_doc"] + " " + df["_mem"])
        mask = pd.Series(True, index=df.index)
        for t in tokens:
            mask &= col.str.contains(t, regex=False)
        if annee:
            mask &= df["_annee"] == int(annee)
        hit = df[mask]
        sids = (hit.sort_values("Date de soutenance", ascending=False)["_sid"].drop_duplicates().tolist())
        total = len(sids)
        for sid in sids[:MAX_RESULTS]:
            rows = df[df["_sid"] == sid]
            first = rows.iloc[0]
            matched = set(hit[hit["_sid"] == sid].index)
            members = []
            for idx, r in rows.iterrows():
                members.append({
                    "id": idx, "key": r["_mem"],
                    "name": f"{civilite(r['Membre - Sexe'])} {full_name(r['Membre - Nom'], r['Membre - Prénom'])}",
                    "grade": r["Membre - Grade"], "etab": r["Membre - Établissement"],
                    "code": r["Code fonction"], "role": default_role(r["Code fonction"]),
                    "matched": idx in matched and mode != "doctorant",
                    "known_code": r["Code fonction"].strip() in DEFAULT_ROLE_BY_CODE,
                })
            groups.append({
                "sid": sid, "doctorant": f"{civilite(first['Doctorant - Sexe'])} {full_name(first['Doctorant - Nom'], first['Doctorant - Prénom'])}",
                "cne": first["CNE"], "type": first["Type de doctorat"],
                "date": first["Date de soutenance"].strftime("%d/%m/%Y") if pd.notna(first["Date de soutenance"]) else "",
                "titre": " ".join(t for t, *_ in parse_title(first["Titre"])) or "(titre non renseigné)",
                "members": members,
            })
    people = []
    if q and mode != "doctorant":
        pm = pd.Series(True, index=df.index)
        for t in norm(q).split():
            pm &= df["_mem"].str.contains(t, regex=False)
        if annee:
            pm &= df["_annee"] == int(annee)
        for key in df[pm]["_mem"].drop_duplicates().tolist():
            allr = df[df["_mem"] == key]
            f = allr.iloc[0]
            people.append({"key": key, "name": full_name(f["Membre - Nom"], f["Membre - Prénom"]),
                           "n": allr["_sid"].nunique(), "etab": f["Membre - Établissement"],
                           "y0": allr["_annee"].min(), "y1": allr["_annee"].max()})
        people.sort(key=lambda x: -x["n"])
    years = sorted(df["_annee"].dropna().unique().astype(int), reverse=True)
    return render_template("index.html", q=q, mode=mode, annee=annee, years=years, groups=groups,
                           total=total, shown=len(groups), people=people[:10], n_people=len(people), roles=list(ROLES), n_rows=len(df))


@app.route("/attestation/<int:row_id>")
def attestation(row_id):
    df = get_data()
    if row_id not in df.index:
        abort(404)
    row = df.loc[row_id]
    role = request.args.get("role") or default_role(row["Code fonction"])
    if role not in ROLES:
        abort(400)
    return send_file(build_docx(row, role), as_attachment=True, download_name=file_name(row),
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


@app.route("/attestations_zip")
def attestations_zip():
    """Toutes les attestations d'une soutenance (qualité par défaut de chaque membre)."""
    df = get_data()
    sid = request.args.get("sid", "")
    rows = df[df["_sid"] == sid]
    if rows.empty:
        abort(404)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for _, r in rows.iterrows():
            z.writestr(file_name(r), build_docx(r, default_role(r["Code fonction"])).read())
    out.seek(0)
    return send_file(out, as_attachment=True, mimetype="application/zip",
                     download_name=f"Attestations_{ascii_slug(rows.iloc[0]['Doctorant - Nom'])}.zip")


@app.route("/membre")
def membre():
    """Historique complet d'un membre : toutes les soutenances auxquelles il a participé."""
    key = request.args.get("k", "")
    rows = member_rows(key)
    if rows.empty:
        abort(404)
    first = rows.iloc[0]
    entries = history_entries(rows)
    by_role, by_year, by_type = {}, {}, {}
    for e in entries:
        by_role[e["role_label"]] = by_role.get(e["role_label"], 0) + 1
        by_type[e["type"]] = by_type.get(e["type"], 0) + 1
        if e["annee"] != "":
            by_year[e["annee"]] = by_year.get(e["annee"], 0) + 1
    years = sorted(by_year)
    return render_template(
        "history.html", key=key, entries=entries,
        civ=civilite(first["Membre - Sexe"]), name=full_name(first["Membre - Nom"], first["Membre - Prénom"]),
        grade=first["Membre - Grade"], etab=first["Membre - Établissement"],
        total=len(entries), y0=years[0] if years else "", y1=years[-1] if years else "",
        by_role=sorted(by_role.items(), key=lambda kv: -kv[1]),
        by_type=sorted(by_type.items(), key=lambda kv: -kv[1]),
        by_year=sorted(by_year.items(), reverse=True), roles=list(ROLES),
        back=request.args.get("back", ""))


@app.route("/membre/export.xlsx")
def membre_export():
    """Historique d'un membre au format Excel."""
    key = request.args.get("k", "")
    rows = member_rows(key)
    if rows.empty:
        abort(404)
    ents = history_entries(rows)
    out_df = pd.DataFrame([{
        "Date de soutenance": e["date"], "Doctorant": e["doctorant"], "CNE": e["cne"],
        "Type": e["type"], "Titre": e["titre"], "Qualité": e["role_label"],
        "Code fonction": e["code"], "Grade": e["grade"], "Établissement": e["etab"],
    } for e in ents])
    buf = io.BytesIO()
    out_df.to_excel(buf, index=False, sheet_name="Historique")
    buf.seek(0)
    f = rows.iloc[0]
    return send_file(buf, as_attachment=True,
                     download_name=f"Historique_{ascii_slug(f['Membre - Nom'])}_{ascii_slug(f['Membre - Prénom'])}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/membre/attestations_zip")
def membre_zip():
    """Une attestation par soutenance pour ce membre (qualité par défaut), dans un .zip."""
    key = request.args.get("k", "")
    rows = member_rows(key)
    if rows.empty:
        abort(404)
    out, used = io.BytesIO(), set()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for _, r in rows.iterrows():
            name = file_name(r)
            while name in used:  # même doctorant homonyme / double participation
                name = name.replace(".docx", "_2.docx")
            used.add(name)
            z.writestr(name, build_docx(r, default_role(r["Code fonction"])).read())
    out.seek(0)
    f = rows.iloc[0]
    return send_file(out, as_attachment=True, mimetype="application/zip",
                     download_name=f"Attestations_{ascii_slug(f['Membre - Nom'])}_{ascii_slug(f['Membre - Prénom'])}.zip")


@app.route("/membre/historique.docx", methods=["GET", "POST"])
def membre_historique_docx():
    """Une seule attestation Word listant toutes les soutenances d'un membre.
    Si des cases sont cochées (ids), seules ces soutenances sont incluses ; la qualité de chaque
    ligne peut être modifiée (champ role_<id>), sinon la qualité par défaut est utilisée."""
    key = request.values.get("k", "")
    rows = member_rows(key)
    if rows.empty:
        abort(404)
    ids = {int(i) for i in request.values.getlist("ids") if i.isdigit()}
    if ids:
        rows = rows[rows.index.isin(ids)]
        if rows.empty:
            abort(400)
    rows = rows.sort_values("Date de soutenance", ascending=True, na_position="last", kind="stable")
    roles = {}
    for idx in rows.index:
        r = request.values.get(f"role_{idx}")
        if r:
            if r not in ROLES:
                abort(400)
            roles[idx] = r
    f = rows.iloc[0]
    return send_file(build_history_docx(rows, roles), as_attachment=True,
                     download_name=f"Attestation_Historique_{ascii_slug(f['Membre - Nom'])}_{ascii_slug(f['Membre - Prénom'])}.docx",
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)