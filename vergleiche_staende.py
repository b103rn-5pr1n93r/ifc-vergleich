"""Vergleicht zwei IFC-Stände nach Eigenschaften, ohne GlobalId und (standardmäßig) ohne Lage.

Als Programm mit Oberfläche:   python vergleich_app.py
Auf der Kommandozeile:         python vergleiche_staende.py Stand_A.ifc Stand_B.ifc
Englische Ausgabe:             python vergleiche_staende.py --en Stand_A.ifc Stand_B.ifc

Jedes Element bekommt einen Fingerabdruck aus den gewählten Vergleichsfeldern
(Standard: Klasse, Typ, Geschoss, Fläche, Länge, Maße). Für jeden Fingerabdruck wird
gezählt, wie oft er in Stand A und in Stand B vorkommt. Gleich viele Elemente bedeuten:
unverändert, egal welche GlobalId sie tragen oder wo sie sitzen. Abweichungen in der
Anzahl sind die Änderungen. Die drei Maße eines Elements werden der Größe nach
sortiert verglichen (ein gedrehtes Element gilt als gleich), gerundet wird standardmäßig
auf 1 mm bzw. 0,001 m² (einstellbar).
Zusätzlich lassen sich weitere Felder (PredefinedType, ObjectType, Material,
übergeordnetes Element) und beliebige Eigenschaften aus den Property- und
Quantity-Sets (z. B. Pset_WallCommon.FireRating) in den Vergleich aufnehmen.

Hinweis: Hilfsmittel ohne Gewähr. Ergebnisse vor Abrechnung oder Nachträgen prüfen.
"""
import datetime
import math
import sys
import uuid
import zipfile
from collections import Counter, defaultdict

import pandas as pd

VERSION = "1.5"
SPRACHEN = ("de", "en")
HAFTUNGSHINWEISE = {
    "de": ("Hilfsmittel ohne Gewähr. Die Ergebnisse hängen von der Qualität der IFC-Daten ab "
           "und sind vor Abrechnung, Nachträgen oder anderen Entscheidungen zu prüfen."),
    "en": ("Aid without warranty. The results depend on the quality of the IFC data and must be "
           "checked before billing, claims or other decisions."),
}
HAFTUNGSHINWEIS = HAFTUNGSHINWEISE["de"]


def sprache_von(sprache):
    """Gültiger Sprachcode ("de" oder "en"), sonst "de"."""
    return sprache if sprache in SPRACHEN else "de"

STANDARD_KLASSEN = ["IfcPlate", "IfcMember", "IfcWindow", "IfcDoor"]
KLASSEN = STANDARD_KLASSEN
FLAECHE = ["NetArea", "GrossArea", "Area"]
LAENGE = ["Length"]
RUND = 3  # Nachkommastellen für Ausgabe und Summen
# Vergleichsgenauigkeit: Längen, Maße und Lage in mm, Flächen in m²
STANDARD_GENAUIGKEIT = {"mm": 1.0, "m2": 0.001}
GENAUIGKEIT_MM = [1, 2, 5, 10, 20, 50]
GENAUIGKEIT_M2 = [0.001, 0.01, 0.1, 1.0]

# Standard-Vergleichsfelder. "Masse" sind die drei Abmessungen, der Größe nach sortiert.
STANDARD_FELDER = ["Klasse", "Typ", "Geschoss", "Flaeche_m2", "Laenge_m", "Masse"]
VERGLEICHSFELDER = STANDARD_FELDER
OPTIONALE_FELDER = ["PredefinedType", "ObjectType", "Material", "Uebergeordnet"]
# Auswahl in der Oberfläche: (Schlüssel, Beschriftung). "Lage" steht für x, y, z.
BASISFELDER = [("Klasse", "IFC-Klasse"), ("Typ", "Typ"), ("Geschoss", "Geschoss"),
               ("Flaeche_m2", "Fläche"), ("Laenge_m", "Länge"),
               ("Masse", "Maße (sortiert)"), ("Lage", "Lage (x, y, z)"),
               ("PredefinedType", "Vordefinierter Typ (PredefinedType)"),
               ("ObjectType", "Objekttyp (ObjectType)"),
               ("Material", "Material"),
               ("Uebergeordnet", "Übergeordnetes Element (z. B. Vorhangfassade)")]
BASISFELDER_EN = [("Klasse", "IFC class"), ("Typ", "Type"), ("Geschoss", "Storey"),
                  ("Flaeche_m2", "Area"), ("Laenge_m", "Length"),
                  ("Masse", "Dimensions (sorted)"), ("Lage", "Position (x, y, z)"),
                  ("PredefinedType", "Predefined type (PredefinedType)"),
                  ("ObjectType", "Object type (ObjectType)"),
                  ("Material", "Material"),
                  ("Uebergeordnet", "Parent element (e.g. curtain wall)")]


def basisfelder(sprache="de"):
    return BASISFELDER_EN if sprache == "en" else BASISFELDER
BASIS_SCHLUESSEL = {"Klasse", "Typ", "Geschoss", "Flaeche_m2", "Laenge_m", "Masse", "x", "y", "z"} | set(OPTIONALE_FELDER)
GEOMETRIEFELDER = {"Masse", "x", "y", "z"}
SCAN_STICHPROBE = 500  # Elemente je Klasse, aus denen die verfügbaren Eigenschaften gelesen werden


def versionen():
    v = {"Programm": VERSION, "Python": sys.version.split()[0], "pandas": pd.__version__}
    for name in ("ifcopenshell", "openpyxl"):
        try:
            modul = __import__(name)
            v[name] = str(getattr(modul, "version", None) or getattr(modul, "__version__", "?"))
        except Exception:
            v[name] = "nicht installiert / not installed"
    return v


# --- Einlesen (benötigt IfcOpenShell) -------------------------------------
def menge(element, namen):
    import ifcopenshell.util.element as el
    for props in el.get_psets(element, qtos_only=True).values():
        for name in namen:
            wert = props.get(name)
            if isinstance(wert, (int, float)):
                return wert
    return None


def flache_eigenschaften(element):
    """Alle Eigenschaften und Mengen eines Elements als {"Pset.Eigenschaft": Wert}."""
    import ifcopenshell.util.element as el
    flach = {}
    for pset, werte in el.get_psets(element).items():
        for name, w in werte.items():
            if name != "id":
                flach["%s.%s" % (pset, name)] = w
    return flach


def uebergeordnet(element):
    """Das Element, dem dieses als Teil zugeordnet ist (z. B. die Vorhangfassade), sonst None."""
    zuordnung = getattr(element, "Decomposes", None)
    return zuordnung[0].RelatingObject if zuordnung else None


def raum(element):
    """Geschoss (allgemein: räumlicher Container). Teile einer Baugruppe, etwa einer
    Vorhangfassade, haben keinen eigenen Container und erben ihn vom übergeordneten Element."""
    e = element
    for _ in range(10):
        enthalten = getattr(e, "ContainedInStructure", None)
        if enthalten:
            return enthalten[0].RelatingStructure
        e = uebergeordnet(e)
        if e is None:
            return None
    return None


def typname(element, typ):
    """Name des Typobjekts, sonst der Name des Elements. Der zweite Wert sagt, ob auf den Namen
    zurückgegriffen wurde."""
    if typ is not None and getattr(typ, "Name", None):
        return typ.Name, False
    return element.Name, True


def vordef_typ(element, typ):
    """PredefinedType: Hat das Element ein Typobjekt, gilt dessen Angabe, sonst die des Elements.
    Bei USERDEFINED steht der benutzerdefinierte Typ im ObjectType (bzw. ElementType des Typobjekts)."""
    pt = getattr(typ, "PredefinedType", None) if typ is not None else None
    if not pt or pt == "NOTDEFINED":
        pt = getattr(element, "PredefinedType", None) or pt
    if pt == "USERDEFINED":
        nutzer = getattr(element, "ObjectType", None) or (getattr(typ, "ElementType", None) if typ is not None else None)
        return "USERDEFINED: %s" % nutzer if nutzer else "USERDEFINED"
    return pt


def materialname(element):
    import ifcopenshell.util.element as el
    try:
        m = el.get_material(element)
    except Exception:
        return None
    if m is None:
        return None
    return getattr(m, "Name", None) or getattr(m, "LayerSetName", None) or m.is_a()


def lage(element, skala):
    """Ursprung des Elements in Weltkoordinaten (Meter), sonst None."""
    import ifcopenshell.util.placement as placement
    try:
        m = placement.get_local_placement(element.ObjectPlacement)
        return float(m[0][3]) * skala, float(m[1][3]) * skala, float(m[2][3]) * skala
    except Exception:
        return None, None, None


def geometrie(element, skala):
    """Lage (Ursprung in Weltkoordinaten), Abmessung (am Bauteil ausgerichteter Hüllquader) und
    achsparalleler Hüllquader in Weltkoordinaten (für die Kamera im BCF), alles in Metern."""
    import ifcopenshell.geom
    x, y, z = lage(element, skala)
    box = None
    try:
        import numpy as np
        form = ifcopenshell.geom.create_shape(ifcopenshell.geom.settings(), element)
        verts = form.geometry.verts
        # Am Bauteil ausgerichteter Hüllquader (Hauptachsen der Eckpunkte): Ein im IFC leicht
        # gedrehtes Profil wird so nicht breiter gemessen als es ist.
        v = np.array(verts, dtype=float).reshape(-1, 3)
        c = v - v.mean(axis=0)
        _, achsen = np.linalg.eigh(c.T @ c)
        p = c @ achsen
        dx, dy, dz = (float(w) for w in p.max(axis=0) - p.min(axis=0))
        try:
            import ifcopenshell.util.shape as us
            t = us.get_shape_matrix(form)
            w = v @ t[:3, :3].T + t[:3, 3]
            box = tuple(float(a) for a in w.min(axis=0)) + tuple(float(a) for a in w.max(axis=0))
        except Exception:
            box = None
    except Exception:
        dx = dy = dz = None
    return x, y, z, dx, dy, dz, box


def scanne_modell(pfad):
    """Welche IFC-Klassen und welche Eigenschaften enthält das Modell?"""
    import ifcopenshell
    import ifcopenshell.util.element as el
    modell = ifcopenshell.open(pfad)
    anzahl, props, gesehen = Counter(), defaultdict(set), Counter()
    for e in modell.by_type("IfcElement"):
        klasse = e.is_a()
        anzahl[klasse] += 1
        if gesehen[klasse] >= SCAN_STICHPROBE:
            continue
        gesehen[klasse] += 1
        for pset, werte in el.get_psets(e).items():
            for name in werte:
                if name != "id":
                    props[klasse].add("%s.%s" % (pset, name))
    try:
        vorhang = modell.by_type("IfcCurtainWall")
    except Exception:
        vorhang = []
    return {"klassen": dict(anzahl), "props": {k: sorted(v) for k, v in props.items()},
            "vorhangfassaden": {"anzahl": len(vorhang),
                                "mit_teilen": sum(1 for c in vorhang if getattr(c, "IsDecomposedBy", None))}}


def lese_modell(pfad, klassen=None, extra=(), mit_geometrie=True, optionale=()):
    """Liest die Elemente der gewählten Klassen als {GlobalId: Datensatz}."""
    import ifcopenshell
    import ifcopenshell.util.element as el
    import ifcopenshell.util.unit as unit
    modell = ifcopenshell.open(pfad)
    try:
        skala = float(unit.calculate_unit_scale(modell))
    except Exception:
        skala = 1.0
    daten = {}
    for klasse in klassen or STANDARD_KLASSEN:
        try:
            elemente = modell.by_type(klasse)
        except Exception:
            continue
        for e in elemente:
            if e.GlobalId in daten:
                continue
            typ = el.get_type(e)
            ebene = raum(e)
            elter = uebergeordnet(e)
            if mit_geometrie:
                x, y, z, dx, dy, dz, box = geometrie(e, skala)
            else:   # ohne Geometrie nur der Ursprung, als Kameraziel im BCF
                (x, y, z), dx, dy, dz = lage(e, skala), None, None, None
                box = (x, y, z, x, y, z) if None not in (x, y, z) else None
            name_typ, aus_name = typname(e, typ)
            flaeche, laenge = menge(e, FLAECHE), menge(e, LAENGE)
            fl_abg = la_abg = False
            if mit_geometrie and None not in (dx, dy, dz):   # Ersatz, wenn das IFC keine Mengen enthält
                d = sorted([dx, dy, dz])
                if flaeche is None and e.is_a("IfcPlate"):
                    flaeche, fl_abg = d[1] * d[2], True
                if laenge is None and e.is_a("IfcMember"):
                    laenge, la_abg = d[2], True
                if e.is_a("IfcMember"):   # Ansichtsfläche: schmalere Querschnittsseite × Länge
                    flaeche, fl_abg = d[0] * (laenge or d[2]), True
            satz = {
                "Kennung": e.Tag or e.GlobalId, "GlobalId": e.GlobalId, "Tag": e.Tag, "Klasse": e.is_a(), "Typ": name_typ,
                "Geschoss": ebene.Name if ebene else None,
                "Flaeche_m2": flaeche, "Laenge_m": laenge,
                "x": x, "y": y, "z": z, "dx": dx, "dy": dy, "dz": dz,
                "ElternKlasse": elter.is_a() if elter else None,
                "_Box": box, "_Typ_aus_Name": aus_name, "_Flaeche_abgeleitet": fl_abg, "_Laenge_abgeleitet": la_abg,
            }
            if "PredefinedType" in optionale:
                satz["PredefinedType"] = vordef_typ(e, typ)
            if "ObjectType" in optionale:
                satz["ObjectType"] = getattr(e, "ObjectType", None)
            if "Material" in optionale:
                satz["Material"] = materialname(e)
            if "Uebergeordnet" in optionale:
                satz["Uebergeordnet"] = (getattr(elter, "Name", None) or elter.is_a()) if elter else None
            if extra:
                flach = flache_eigenschaften(e)
                for name in extra:
                    satz[name] = flach.get(name)
            daten[e.GlobalId] = satz
    return daten


# --- Vergleich (reine Python-Logik) ----------------------------------------
def runde(v):
    return round(v, RUND) if isinstance(v, float) else v


def raster(v, schritt):
    """Rundet v auf ein Vielfaches von schritt."""
    return round(round(v / schritt) * schritt, 6)


def wert(d, feld, genauigkeit=None, sprache="de"):
    g = genauigkeit or STANDARD_GENAUIGKEIT
    meter = g["mm"] / 1000.0
    if feld == "Masse":
        maße = [d["dx"], d["dy"], d["dz"]]
        if None in maße:
            return None
        return " × ".join(mm_text(raster(m, meter) * 1000, sprache) for m in sorted(maße))
    v = d.get(feld)
    if isinstance(v, float):
        if feld == "Flaeche_m2":
            return raster(v, g["m2"])
        if feld in ("Laenge_m", "x", "y", "z"):
            return raster(v, meter)
        return round(v, RUND)
    if isinstance(v, (list, tuple, dict, set)) or hasattr(v, "is_a"):
        return str(v)
    return v


def mm_text(v, sprache="de"):
    """Millimeter deutsch: Tausenderpunkt, Dezimalkomma (z. B. 1.150 oder 12,5),
    englisch: Tausenderkomma, Dezimalpunkt (1,150 oder 12.5)."""
    t = ("%.1f" % v).rstrip("0").rstrip(".")
    ganz, _, rest = t.partition(".")
    neg = ganz.startswith("-")
    ganz = ganz.lstrip("-")
    tausender, dezimal = (",", ".") if sprache == "en" else (".", ",")
    ganz = "{:,}".format(int(ganz)).replace(",", tausender)
    return ("-" if neg else "") + ganz + (dezimal + rest if rest else "")


# Spaltenköpfe für Anzeige und Excel (intern bleiben die ASCII-Namen)
KOPF = {"Flaeche_m2": "Fläche m²", "Laenge_m": "Länge m", "Masse": "Maße mm", "Stueck A": "Stück A",
        "Stueck B": "Stück B", "Stueck Diff": "Stück Diff.", "Differenz": "Diff.",
        "Flaeche_m2 A": "Fläche m² A", "Flaeche_m2 B": "Fläche m² B", "Flaeche_m2 Diff": "Fläche m² Diff.",
        "Laenge_m A": "Länge m A", "Laenge_m B": "Länge m B", "Laenge_m Diff": "Länge m Diff."}
KOPF_EN = {"Nr": "No.", "Klasse": "Class", "Typ": "Type", "Geschoss": "Storey", "Flaeche_m2": "Area m²",
           "Laenge_m": "Length m", "Masse": "Dimensions mm", "Uebergeordnet": "Parent element",
           "Stueck A": "Qty A", "Stueck B": "Qty B", "Stueck Diff": "Qty diff.", "Differenz": "Diff.",
           "Elemente": "Elements", "Stand": "Model",
           "Flaeche_m2 A": "Area m² A", "Flaeche_m2 B": "Area m² B", "Flaeche_m2 Diff": "Area m² diff.",
           "Laenge_m A": "Length m A", "Laenge_m B": "Length m B", "Laenge_m Diff": "Length m diff."}


def kopf(sprache="de"):
    return KOPF_EN if sprache == "en" else KOPF


def anzeige(df, sprache="de"):
    return df.rename(columns=kopf(sprache))


def fingerabdruck(d, felder, genauigkeit=None, sprache="de"):
    return tuple(wert(d, f, genauigkeit, sprache) for f in felder)


def zaehle(daten, felder, genauigkeit=None, sprache="de"):
    gruppen = defaultdict(list)
    for d in daten.values():
        gruppen[fingerabdruck(d, felder, genauigkeit, sprache)].append(d)
    return gruppen


EXCEL_ZELLE_MAX = 32000  # Excel erlaubt höchstens 32.767 Zeichen je Zelle


def liste(saetze):
    """Alle Kennungen, sortiert und durch Komma getrennt."""
    return ", ".join(sorted(str(d["Kennung"]) for d in saetze))


def fuer_excel(text, sprache="de"):
    if isinstance(text, str) and len(text) > EXCEL_ZELLE_MAX:
        rest = " ... (full list on sheet Elements)" if sprache == "en" else " ... (vollständige Liste im Blatt Elemente)"
        return text[:EXCEL_ZELLE_MAX].rsplit(", ", 1)[0] + rest
    return text


def expandiere(felder):
    """Ersetzt "Lage" durch x, y, z."""
    aus = []
    for f in felder:
        aus.extend(["x", "y", "z"] if f == "Lage" else [f])
    return aus


HINWEIS_TEXTE = {
    "de": {
        "leer": "%s: Es wurden keine Elemente der gewählten Klassen gefunden.",
        "geschoss": "%s: Bei %d von %d Elementen ist kein Geschoss zugeordnet.",
        "geometrie": "%s: Die Geometrie ließ sich bei %d von %d Elementen nicht lesen. "
                     "Maße und Lage werden dort nicht verglichen.",
        "flaeche": "%s: Bei %d Platten, Stäben, Fenstern oder Türen fehlt die Fläche.",
        "laenge": "%s: Bei %d Stäben (IfcMember) fehlt die Länge.",
        "abgeleitet": "%s: Das IFC enthält keine Mengenangaben. Fläche (bei %d Platten) und Länge "
                      "(bei %d Stäben) wurden aus dem Hüllquader abgeleitet. Das ist bei einfachen "
                      "Formen genau, sonst eine Näherung.",
        "typ_name": "%s: Bei %d Elementen ohne Typobjekt ist der Name fast immer verschieden "
                    "(vermutlich mit Nummer oder ID). Der Vergleich nach „Typ“ ist dann "
                    "unzuverlässig. „Typ“ abwählen oder ObjectType bzw. PredefinedType verwenden.",
        "ohne_typ": "%s: %d Elemente haben kein Typobjekt, als Typ dient ihr Name.",
        "vorhang": "%s: IfcCurtainWall ist zusammen mit ihren Teilen (%d Elemente) gewählt. "
                   "Flächen und Längen werden dadurch doppelt gezählt. Entweder die Teile "
                   "vergleichen und IfcCurtainWall abwählen, oder umgekehrt.",
    },
    "en": {
        "leer": "%s: No elements of the selected classes were found.",
        "geschoss": "%s: %d of %d elements have no storey assigned.",
        "geometrie": "%s: The geometry of %d of %d elements could not be read. "
                     "Dimensions and position are not compared for them.",
        "flaeche": "%s: The area is missing for %d plates, members, windows or doors.",
        "laenge": "%s: The length is missing for %d members (IfcMember).",
        "abgeleitet": "%s: The IFC contains no quantities. Area (for %d plates) and length "
                      "(for %d members) were derived from the bounding box. This is exact for simple "
                      "shapes, otherwise an approximation.",
        "typ_name": "%s: For %d elements without a type object the name is almost always different "
                    "(probably containing a number or ID). Comparing by “Type” is then unreliable. "
                    "Deselect “Type” or use ObjectType or PredefinedType instead.",
        "ohne_typ": "%s: %d elements have no type object, their name is used as type.",
        "vorhang": "%s: IfcCurtainWall is selected together with its parts (%d elements). "
                   "Areas and lengths are therefore counted twice. Either compare the parts and "
                   "deselect IfcCurtainWall, or the other way round.",
    },
}


def hinweise_fuer(daten, name, klassen, felder, sprache="de"):
    """Datenqualität: Was ist beim Lesen eines Modells aufgefallen? Gibt (Stufe, Text) zurück,
    Stufe ist immer "Warnung" oder "Hinweis" (Übersetzung erst bei der Ausgabe)."""
    t = HINWEIS_TEXTE[sprache_von(sprache)]
    h, n = [], len(daten)
    if n == 0:
        return [("Warnung", t["leer"] % name)]
    elemente = list(daten.values())
    if "Geschoss" in felder:
        k = sum(1 for d in elemente if d["Geschoss"] is None)
        if k:
            h.append(("Hinweis", t["geschoss"] % (name, k, n)))
    if GEOMETRIEFELDER & set(felder):
        k = sum(1 for d in elemente if None in (d["dx"], d["dy"], d["dz"]))
        if k:
            h.append(("Warnung", t["geometrie"] % (name, k, n)))
    k = sum(1 for d in elemente if d["Klasse"] in ("IfcPlate", "IfcWindow", "IfcDoor", "IfcMember") and d["Flaeche_m2"] is None)
    if k:
        h.append(("Hinweis", t["flaeche"] % (name, k)))
    k = sum(1 for d in elemente if d["Klasse"] == "IfcMember" and d["Laenge_m"] is None)
    if k:
        h.append(("Hinweis", t["laenge"] % (name, k)))
    fa = sum(1 for d in elemente if d.get("_Flaeche_abgeleitet") and d["Klasse"] != "IfcMember")
    la = sum(1 for d in elemente if d.get("_Laenge_abgeleitet"))
    if fa or la:
        h.append(("Hinweis", t["abgeleitet"] % (name, fa, la)))
    ohne_typ = [d for d in elemente if d.get("_Typ_aus_Name")]
    if ohne_typ:
        verschieden = len({(d["Klasse"], d["Typ"]) for d in ohne_typ})
        if len(ohne_typ) >= 10 and verschieden > 0.8 * len(ohne_typ):
            h.append(("Warnung", t["typ_name"] % (name, len(ohne_typ))))
        else:
            h.append(("Hinweis", t["ohne_typ"] % (name, len(ohne_typ))))
    if "IfcCurtainWall" in klassen:
        teile = sum(1 for d in elemente if d.get("ElternKlasse") == "IfcCurtainWall")
        if teile and any(d["Klasse"] == "IfcCurtainWall" for d in elemente):
            h.append(("Warnung", t["vorhang"] % (name, teile)))
    return h


def vergleiche(alt, neu, felder=None, genauigkeit=None, sprache="de"):
    felder = expandiere(felder or VERGLEICHSFELDER)
    ga, gn = zaehle(alt, felder, genauigkeit, sprache), zaehle(neu, felder, genauigkeit, sprache)

    zeilen, einzeln, unveraendert, gruppen = [], [], 0, {}
    for fp in set(ga) | set(gn):
        a, n = ga.get(fp, []), gn.get(fp, [])
        unveraendert += min(len(a), len(n))
        if len(a) != len(n):
            zeile = dict(zip(felder, fp))
            zeile.update({"_i": len(zeilen), "Stueck A": len(a), "Stueck B": len(n), "Differenz": len(n) - len(a),
                          "Elemente": liste(n if len(n) > len(a) else a)})
            zeilen.append(zeile)
            gruppen[zeile["_i"]] = (a, n)
            for stand, saetze in (("A", a), ("B", n)):
                for d in saetze:
                    einzeln.append({"_i": zeile["_i"], "Stand": stand, "GlobalId": d.get("GlobalId"),
                                    "Tag": d.get("Tag"), "Klasse": d.get("Klasse"), "Typ": d.get("Typ"),
                                    "Geschoss": d.get("Geschoss")})
    spalten = ["Nr"] + list(felder) + ["Stueck A", "Stueck B", "Differenz", "Elemente"]
    aenderungen = pd.DataFrame(zeilen, columns=["_i"] + spalten[1:])
    if len(aenderungen):
        sortierung = [f for f in ("Klasse", "Typ", "Geschoss") if f in felder] or ["Differenz"]
        aenderungen = aenderungen.sort_values(sortierung, na_position="last")
    nr = {i: k + 1 for k, i in enumerate(aenderungen["_i"])}
    aenderungen.insert(0, "Nr", [nr[i] for i in aenderungen["_i"]])
    aenderungen = aenderungen[spalten]
    # Eine Zeile je Element der geänderten Gruppen; "Nr" verweist auf die Zeile in den Änderungen.
    elemente = pd.DataFrame(einzeln, columns=["_i", "Stand", "GlobalId", "Tag", "Klasse", "Typ", "Geschoss"])
    elemente.insert(0, "Nr", [nr[i] for i in elemente["_i"]])
    elemente = (elemente.drop(columns="_i")
                .sort_values(["Nr", "Stand", "Tag", "GlobalId"], na_position="last").reset_index(drop=True))

    def je_typ(daten):
        df = pd.DataFrame(list(daten.values()), columns=["Klasse", "Typ", "Flaeche_m2", "Laenge_m"])
        return (df.groupby(["Klasse", "Typ"], dropna=False)
                  .agg(Stueck=("Typ", "size"),
                       Flaeche_m2=("Flaeche_m2", lambda s: s.sum(min_count=1)),
                       Laenge_m=("Laenge_m", lambda s: s.sum(min_count=1)))
                  .reset_index())

    z = je_typ(alt).merge(je_typ(neu), on=["Klasse", "Typ"], how="outer", suffixes=(" A", " B"))
    z["Stueck A"] = z["Stueck A"].fillna(0).astype(int)
    z["Stueck B"] = z["Stueck B"].fillna(0).astype(int)
    z["Stueck Diff"] = z["Stueck B"] - z["Stueck A"]
    for name in ("Flaeche_m2", "Laenge_m"):
        a, b = z[name + " A"], z[name + " B"]
        z[name + " Diff"] = (b.fillna(0) - a.fillna(0)).where(a.notna() | b.notna()).round(3)
    z = z[["Klasse", "Typ", "Stueck A", "Stueck B", "Stueck Diff",
           "Flaeche_m2 A", "Flaeche_m2 B", "Flaeche_m2 Diff",
           "Laenge_m A", "Laenge_m B", "Laenge_m Diff"]].sort_values(["Klasse", "Typ"], na_position="last")

    zugefuegt = int(aenderungen.loc[aenderungen["Differenz"] > 0, "Differenz"].sum()) if len(aenderungen) else 0
    weggefallen = int(-aenderungen.loc[aenderungen["Differenz"] < 0, "Differenz"].sum()) if len(aenderungen) else 0
    return {"Zusammenfassung": z, "Aenderungen": aenderungen, "Elemente": elemente, "unveraendert": unveraendert,
            "Gruppen": {nr[i]: g for i, g in gruppen.items()},
            "zugefuegt": zugefuegt, "weggefallen": weggefallen}


# --- BCF-Export -------------------------------------------------------------
# Eine .bcfzip (BCF 2.1, buildingSMART) mit einem Thema je Zeile der Änderungen. Jedes Thema hat
# bis zu zwei Ansichten: zuerst der Stand mit mehr Elementen (B bei zugefügten, A bei entfallenen),
# dann der andere Stand. Die Ansicht markiert die Elemente über ihre GlobalId (Auswahl und Farbe)
# und richtet die Kamera auf ihren gemeinsamen Hüllquader.
BCF_FARBE = {"A": "FFC8102E", "B": "FF1A7F37"}   # ARGB: A rot, B grün
BCF_AUTOR = "IFC-Vergleich"


def _xml(text):
    return (str(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def _zahl(v, sprache="de"):
    if isinstance(v, float):
        t = ("%.3f" % v).rstrip("0").rstrip(".")
        return t if sprache == "en" else t.replace(".", ",")
    return str(v)


BCF_TEXTE = {
    "de": {
        "projekt": "IFC-Vergleich %s / %s", "elemente": "Elemente", "titel": "Nr %d: %s %s %s%s",
        "ansicht": "Ansicht %d: Modell %s (%s), %d Elemente %s markiert.", "rot": "rot", "gruen": "grün",
        "zugefuegt": "%d zugefügt", "entfallen": "%d entfallen",
        "label_zugefuegt": "zugefügt", "label_entfallen": "entfallen",
        "beschreibung": "%s in Stand B gegenüber Stand A (Stand A: %d Stück, Stand B: %d Stück). "
                        "Fingerabdruck: %s. %s Die Ansichten öffnen, während das genannte Modell geladen ist. "
                        "Die Elemente werden nicht einzeln zugeordnet: markiert sind alle Elemente mit diesem "
                        "Fingerabdruck im jeweiligen Stand.",
    },
    "en": {
        "projekt": "IFC comparison %s / %s", "elemente": "elements", "titel": "No %d: %s %s %s%s",
        "ansicht": "View %d: model %s (%s), %d elements marked %s.", "rot": "red", "gruen": "green",
        "zugefuegt": "%d added", "entfallen": "%d removed",
        "label_zugefuegt": "added", "label_entfallen": "removed",
        "beschreibung": "%s in model B compared with model A (model A: %d pcs, model B: %d pcs). "
                        "Fingerprint: %s. %s Open the views while the named model is loaded. "
                        "Elements are not matched one by one: all elements with this fingerprint "
                        "in the respective model are marked.",
    },
}


def _kamera(saetze):
    """Kamera (Position, Blickrichtung, Oben) auf den gemeinsamen Hüllquader der Elemente."""
    boxen = [d["_Box"] for d in saetze if d.get("_Box")]
    if not boxen:
        return None
    lo = [min(b[k] for b in boxen) for k in range(3)]
    hi = [max(b[k + 3] for b in boxen) for k in range(3)]
    mitte = [(a + b) / 2 for a, b in zip(lo, hi)]
    ausdehnung = [b - a for a, b in zip(lo, hi)]
    radius = max(math.sqrt(sum(e * e for e in ausdehnung)) / 2, 0.5)
    # Waagerecht quer zur längeren Seite blicken (bei einer Fassade frontal), leicht schräg und von oben.
    if ausdehnung[0] >= ausdehnung[1]:
        richtung = [0.35, 1.0, -0.45]
    else:
        richtung = [1.0, 0.35, -0.45]
    betrag = math.sqrt(sum(r * r for r in richtung))
    richtung = [r / betrag for r in richtung]
    abstand = radius / math.sin(math.radians(30)) * 1.15   # Öffnungswinkel 60°
    position = [m - r * abstand for m, r in zip(mitte, richtung)]
    oben = [-richtung[2] * richtung[0], -richtung[2] * richtung[1], 1 - richtung[2] * richtung[2]]
    betrag = math.sqrt(sum(o * o for o in oben))
    oben = [o / betrag for o in oben]
    return position, richtung, oben


def _punkt(name, p):
    return "<%s><X>%.4f</X><Y>%.4f</Y><Z>%.4f</Z></%s>" % (name, p[0], p[1], p[2], name)


def _ansicht(guid, stand, saetze):
    komponenten = "".join('<Component IfcGuid="%s"/>' % _xml(d["GlobalId"]) for d in saetze)
    kamera = _kamera(saetze)
    teile = ['<?xml version="1.0" encoding="UTF-8"?>',
             '<VisualizationInfo Guid="%s">' % guid,
             '<Components>',
             '<ViewSetupHints SpacesVisible="false" SpaceBoundariesVisible="false" OpeningsVisible="false"/>',
             '<Selection>%s</Selection>' % komponenten,
             '<Visibility DefaultVisibility="true"/>',
             '<Coloring><Color Color="%s">%s</Color></Coloring>' % (BCF_FARBE[stand], komponenten),
             '</Components>']
    if kamera:
        position, richtung, oben = kamera
        teile.append("<PerspectiveCamera>%s%s%s<FieldOfView>60</FieldOfView></PerspectiveCamera>"
                     % (_punkt("CameraViewPoint", position), _punkt("CameraDirection", richtung),
                        _punkt("CameraUpVector", oben)))
    teile.append("</VisualizationInfo>")
    return "\n".join(teile)


def schreibe_bcf(erg, felder, namen, ausgabe, sprache="de"):
    """Schreibt die .bcfzip zu einem Ergebnis von vergleiche(). Gibt die Zahl der Themen zurück."""
    sprache = sprache_von(sprache)
    t = BCF_TEXTE[sprache]
    felder = expandiere(felder)
    beschriftung = dict(basisfelder(sprache), x="x", y="y", z="z")
    jetzt = datetime.datetime.now(datetime.timezone.utc).replace(microsecond=0).isoformat()
    with zipfile.ZipFile(ausgabe, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("bcf.version", '<?xml version="1.0" encoding="UTF-8"?>\n'
                   '<Version VersionId="2.1"><DetailedVersion>2.1</DetailedVersion></Version>')
        z.writestr("project.bcfp", '<?xml version="1.0" encoding="UTF-8"?>\n'
                   '<ProjectExtension><Project ProjectId="%s"><Name>%s</Name></Project>'
                   '<ExtensionSchema></ExtensionSchema></ProjectExtension>'
                   % (uuid.uuid4(), _xml(t["projekt"] % tuple(namen))))
        anzahl = 0
        for _, zeile in erg["Aenderungen"].iterrows():
            nr = int(zeile["Nr"])
            a, b = erg["Gruppen"][nr]
            diff = len(b) - len(a)
            zuerst = "B" if diff > 0 else "A"
            staende = [(zuerst, b if zuerst == "B" else a)]
            zweit = "A" if zuerst == "B" else "B"
            if (a if zweit == "A" else b):
                staende.append((zweit, a if zweit == "A" else b))
            merkmale = "; ".join("%s: %s" % (beschriftung.get(f, f),
                                             "–" if pd.isna(zeile[f]) else _zahl(zeile[f], sprache))
                                 for f in felder)
            titel = t["titel"] % (
                nr, "+%d" % diff if diff > 0 else "−%d" % -diff,
                zeile["Klasse"] if "Klasse" in felder else t["elemente"],
                zeile["Typ"] if "Typ" in felder and not pd.isna(zeile["Typ"]) else "",
                " (%s)" % zeile["Geschoss"] if "Geschoss" in felder and not pd.isna(zeile["Geschoss"]) else "")
            ansichten_text = " ".join(
                t["ansicht"] % (k + 1, s, namen[0 if s == "A" else 1], len(ss), t["rot"] if s == "A" else t["gruen"])
                for k, (s, ss) in enumerate(staende))
            beschreibung = t["beschreibung"] % (
                t["zugefuegt"] % diff if diff > 0 else t["entfallen"] % -diff, len(a), len(b),
                merkmale, ansichten_text)
            thema = str(uuid.uuid4())
            ansichten = []
            for k, (stand, saetze) in enumerate(staende):
                vguid = str(uuid.uuid4())
                datei = "viewpoint.bcfv" if k == 0 else "viewpoint_%s.bcfv" % stand
                z.writestr("%s/%s" % (thema, datei), _ansicht(vguid, stand, saetze))
                ansichten.append('<Viewpoints Guid="%s"><Viewpoint>%s</Viewpoint><Index>%d</Index></Viewpoints>'
                                 % (vguid, datei, k))
            dateien = "".join('<File isExternal="true"><Filename>%s</Filename><Date>%s</Date></File>'
                              % (_xml(n), jetzt) for n in namen)
            z.writestr("%s/markup.bcf" % thema, "\n".join([
                '<?xml version="1.0" encoding="UTF-8"?>',
                "<Markup>",
                "<Header>%s</Header>" % dateien,
                '<Topic Guid="%s" TopicType="Info" TopicStatus="Open">' % thema,
                "<Title>%s</Title>" % _xml(titel),
                "<Index>%d</Index>" % nr,
                "<Labels>IFC-Vergleich</Labels>",
                "<Labels>%s</Labels>" % (t["label_zugefuegt"] if diff > 0 else t["label_entfallen"]),
                "<CreationDate>%s</CreationDate>" % jetzt,
                "<CreationAuthor>%s</CreationAuthor>" % BCF_AUTOR,
                "<Description>%s</Description>" % _xml(beschreibung),
                "</Topic>"] + ansichten + ["</Markup>"]))
            anzahl += 1
    return anzahl


# --- Geometrie für die 3D-Ansicht in der App -------------------------------
# Dreiecksnetze aller Bauteile in Weltkoordinaten (Meter), je GlobalId. Der Browser zeigt sie mit
# three.js an. Öffnungen und virtuelle Elemente werden ausgelassen, ebenso Baugruppen mit Teilen
# (z. B. eine Vorhangfassade mit eigener Geometrie), wenn ihre Klasse nicht verglichen wird,
# sonst läge ihre Geometrie doppelt über den Teilen.
ANSICHT_AUSLASSEN = ("IfcFeatureElement", "IfcVirtualElement")


def geometrie_fuer_ansicht(pfad, klassen=()):
    """Gibt (Kopfdaten, Binärdaten) zurück. Binärdaten: alle Eckpunkte als float32 (x, y, z, relativ
    zu Kopfdaten["versatz"]), danach alle Dreiecke als uint32 (Indizes je Element ab 0)."""
    import multiprocessing
    import numpy as np
    import ifcopenshell
    import ifcopenshell.geom
    import ifcopenshell.util.element as el
    modell = ifcopenshell.open(pfad)
    klassen = set(klassen or ())
    kandidaten = [e for e in modell.by_type("IfcElement")
                  if e.Representation and not any(e.is_a(k) for k in ANSICHT_AUSLASSEN)
                  and not (getattr(e, "IsDecomposedBy", None) and e.is_a() not in klassen)]
    netze = []
    if kandidaten:
        einst = ifcopenshell.geom.settings()
        einst.set("use-world-coords", True)
        it = ifcopenshell.geom.iterator(einst, modell, max(1, multiprocessing.cpu_count() - 1), include=kandidaten)
        if it.initialize():
            while True:
                form = it.get()
                v = np.asarray(form.geometry.verts, dtype=np.float64).reshape(-1, 3)
                f = np.asarray(form.geometry.faces, dtype=np.uint32)
                if len(v) and len(f):
                    netze.append((modell.by_id(form.id), v, f))
                if not it.next():
                    break
    if netze:
        lo = np.min([v.min(axis=0) for _, v, _ in netze], axis=0)
        hi = np.max([v.max(axis=0) for _, v, _ in netze], axis=0)
        # Versatz auf 100 m gerundet: hält die Zahlen für float32 klein, auch bei Landeskoordinaten.
        versatz = np.round((lo + hi) / 2 / 100.0) * 100.0
    else:
        versatz = np.zeros(3)
    elemente, punkte, dreiecke, p0, d0 = [], [], [], 0, 0
    for e, v, f in netze:
        typ = el.get_type(e)
        ebene = raum(e)
        elemente.append({"g": e.GlobalId, "tag": e.Tag, "k": e.is_a(), "typ": typname(e, typ)[0],
                         "geschoss": ebene.Name if ebene else None, "name": e.Name,
                         "p": [p0, len(v)], "d": [d0, len(f)]})
        punkte.append((v - versatz).astype(np.float32))
        dreiecke.append(f)
        p0 += len(v)
        d0 += len(f)
    roh = (np.concatenate(punkte).tobytes() + np.concatenate(dreiecke).tobytes()) if netze else b""
    kopf = {"elemente": elemente, "versatz": [float(a) for a in versatz], "punkte": p0, "indizes": d0,
            "ohne_geometrie": len(kandidaten) - len(netze)}
    return kopf, roh


def gesamtflaeche(daten):
    """Fassadenfläche: Summe der Ansichtsflächen aller Teile (Platten, Fenster, Türen, Pfosten und Riegel).
    Eine IfcCurtainWall, deren Teile mitgelesen wurden, zählt nicht noch einmal mit."""
    return sum(d["Flaeche_m2"] for d in daten.values()
               if d["Flaeche_m2"] is not None and d["Klasse"] != "IfcCurtainWall")


STATUS = {"de": ("Neu", "Entfallen", "Anzahl geändert"), "en": ("New", "Removed", "Quantity changed")}


def status(a, b, sprache="de"):
    neu, entfallen, geaendert = STATUS[sprache_von(sprache)]
    return neu if a == 0 else entfallen if b == 0 else geaendert


EXCEL_TEXTE = {
    "de": {"blaetter": ("Zusammenfassung", "Änderungen", "Elemente", "Hinweise", "Einstellungen"),
           "stand": ("Stand A", "Stand B"), "klassen": "Komponenten (IFC-Klassen)",
           "felder": "Vergleichsfelder", "genauigkeit": "Genauigkeit", "genauigkeit_wert": "%s mm bzw. %s m²",
           "version": "Version ", "hinweis": "Hinweis", "einstellung": "Einstellung", "wert": "Wert",
           "stufe": "Stufe", "stufen": {"Warnung": "Warnung", "Hinweis": "Hinweis"}, "status": "Status"},
    "en": {"blaetter": ("Summary", "Changes", "Elements", "Notes", "Settings"),
           "stand": ("Model A", "Model B"), "klassen": "Components (IFC classes)",
           "felder": "Compared properties", "genauigkeit": "Precision", "genauigkeit_wert": "%s mm / %s m²",
           "version": "Version ", "hinweis": "Note", "einstellung": "Setting", "wert": "Value",
           "stufe": "Level", "stufen": {"Warnung": "Warning", "Hinweis": "Note"}, "status": "Status"},
}


def lese_staende(pfad_a, pfad_b, klassen=None, felder=None):
    """Liest beide Dateien für einen Vergleich mit diesen Klassen und Feldern. Gibt (alt, neu) zurück."""
    klassen = list(klassen or STANDARD_KLASSEN)
    felder = expandiere(felder or STANDARD_FELDER)
    optionale = [f for f in felder if f in OPTIONALE_FELDER]
    extra = [f for f in felder if f not in BASIS_SCHLUESSEL]
    geo = any(f in GEOMETRIEFELDER for f in felder) or "IfcMember" in klassen
    return (lese_modell(pfad_a, klassen, extra, geo, optionale),
            lese_modell(pfad_b, klassen, extra, geo, optionale))


def werte_aus(alt, neu, klassen=None, felder=None, ausgabe="staendevergleich.xlsx", namen=("A.ifc", "B.ifc"),
              genauigkeit=None, bcf=None, sprache="de"):
    """Vergleicht zwei eingelesene Stände, schreibt die Excel- und die BCF-Datei in der gewählten
    Sprache ("de" oder "en") und gibt das Ergebnis zurück. Ohne erneutes Einlesen der IFC-Dateien,
    daher auch zum Wechsel der Sprache nach einem Vergleich."""
    sprache = sprache_von(sprache)
    t = EXCEL_TEXTE[sprache]
    k = kopf(sprache)
    klassen = list(klassen or STANDARD_KLASSEN)
    felder = expandiere(felder or STANDARD_FELDER)
    genauigkeit = dict(STANDARD_GENAUIGKEIT, **(genauigkeit or {}))
    erg = vergleiche(alt, neu, felder, genauigkeit, sprache)
    hinweise = (hinweise_fuer(alt, t["stand"][0], klassen, felder, sprache)
                + hinweise_fuer(neu, t["stand"][1], klassen, felder, sprache))
    zahl = (lambda v: "%g" % v) if sprache == "en" else (lambda v: ("%g" % v).replace(".", ","))
    einstellungen = pd.DataFrame(
        [(t["stand"][0], namen[0]), (t["stand"][1], namen[1]),
         (t["klassen"], ", ".join(klassen)),
         (t["felder"], ", ".join(k.get(f, f) for f in felder)),
         (t["genauigkeit"], t["genauigkeit_wert"] % (zahl(genauigkeit["mm"]), zahl(genauigkeit["m2"])))]
        + [(t["version"] + n, v) for n, v in versionen().items()]
        + [(t["hinweis"], HAFTUNGSHINWEISE[sprache])],
        columns=[t["einstellung"], t["wert"]])
    blatt = t["blaetter"]
    with pd.ExcelWriter(ausgabe) as writer:
        anzeige(erg["Zusammenfassung"], sprache).to_excel(writer, sheet_name=blatt[0], index=False)
        aend = erg["Aenderungen"].assign(Elemente=erg["Aenderungen"]["Elemente"].map(lambda x: fuer_excel(x, sprache)))
        aend.insert(1, t["status"], [status(a, b, sprache) for a, b in zip(aend["Stueck A"], aend["Stueck B"])])
        anzeige(aend, sprache).to_excel(writer, sheet_name=blatt[1], index=False)
        anzeige(erg["Elemente"], sprache).to_excel(writer, sheet_name=blatt[2], index=False)
        pd.DataFrame([(t["stufen"][s], x) for s, x in hinweise], columns=[t["stufe"], t["hinweis"]]) \
            .to_excel(writer, sheet_name=blatt[3], index=False)
        einstellungen.to_excel(writer, sheet_name=blatt[4], index=False)
    bcf = bcf or (ausgabe.rsplit(".", 1)[0] + ".bcfzip")
    themen = schreibe_bcf(erg, felder, [str(n).replace("\\", "/").rsplit("/", 1)[-1] for n in namen], bcf, sprache)
    erg.update(anzahl_a=len(alt), anzahl_b=len(neu), flaeche_a=gesamtflaeche(alt),
               flaeche_b=gesamtflaeche(neu), ausgabe=ausgabe, hinweise=hinweise, bcf=bcf, bcf_themen=themen)
    return erg


def vergleiche_dateien(pfad_a, pfad_b, klassen=None, felder=None, ausgabe="staendevergleich.xlsx",
                       namen=None, genauigkeit=None, bcf=None, sprache="de"):
    """Liest beide Dateien, vergleicht, schreibt die Excel- und die BCF-Datei und gibt das Ergebnis zurück.
    bcf: Pfad der .bcfzip, Voreinstellung wie die Excel-Datei mit Endung .bcfzip.
    sprache: "de" oder "en" für Excel, BCF und Hinweise."""
    alt, neu = lese_staende(pfad_a, pfad_b, klassen, felder)
    return werte_aus(alt, neu, klassen, felder, ausgabe, namen or (pfad_a, pfad_b), genauigkeit, bcf, sprache)


CLI_TEXTE = {
    "de": ("Stand A: %d Elemente, Stand B: %d Elemente", "Unverändert: %d, zugefügt: %d, entfallen: %d",
           "Fläche (Paneele und Fenster): A %.2f m², B %.2f m², Differenz %+.2f m²", "Geschrieben:",
           "Geschrieben: %s (%d Themen, eines je Zeile der Änderungen)"),
    "en": ("Model A: %d elements, model B: %d elements", "Unchanged: %d, added: %d, removed: %d",
           "Area (panels and windows): A %.2f m², B %.2f m², difference %+.2f m²", "Written:",
           "Written: %s (%d topics, one per row of the changes)"),
}


def main(pfad_a, pfad_b, ausgabe=None, sprache="de"):
    sprache = sprache_von(sprache)
    ausgabe = ausgabe or ("ifc_comparison.xlsx" if sprache == "en" else "staendevergleich.xlsx")
    erg = vergleiche_dateien(pfad_a, pfad_b, ausgabe=ausgabe, sprache=sprache)
    t = CLI_TEXTE[sprache]
    stufen = EXCEL_TEXTE[sprache]["stufen"]
    print(t[0] % (erg["anzahl_a"], erg["anzahl_b"]))
    print(t[1] % (erg["unveraendert"], erg["zugefuegt"], erg["weggefallen"]))
    print(t[2] % (erg["flaeche_a"], erg["flaeche_b"], erg["flaeche_b"] - erg["flaeche_a"]))
    for stufe, text in erg["hinweise"]:
        print("%s: %s" % (stufen[stufe], text))
    print(t[3], ausgabe)
    print(t[4] % (erg["bcf"], erg["bcf_themen"]))


if __name__ == "__main__":
    argumente = [a for a in sys.argv[1:] if a not in ("--en", "--de")]
    if len(argumente) != 2:
        sys.exit("Aufruf / usage: python vergleiche_staende.py [--en] <Stand_A.ifc> <Stand_B.ifc>")
    main(argumente[0], argumente[1], sprache="en" if "--en" in sys.argv[1:] else "de")
