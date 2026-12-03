# IFC-Stände vergleichen

Version 1.5 · **[English version of this README](README.en.md)**

Vergleicht zwei IFC-Modellstände (z. B. einer Fassade) nach Eigenschaften und zeigt, was zugefügt wurde und was entfallen ist, samt Mengendifferenz. Die Zuordnung läuft über Eigenschaften, nicht über die GlobalId.

![3D-Ansicht der Änderungen](docs/screenshots/05_3d_zeile.png)

**Hilfsmittel ohne Gewähr.** Die Ergebnisse hängen von der Qualität der IFC-Daten ab und sind vor Abrechnung, Nachträgen oder anderen Entscheidungen zu prüfen (siehe LICENSE).

## Start

1. Python 3.10 oder neuer installieren (https://www.python.org).
2. **Windows:** `starte_windows.bat` doppelklicken. **macOS:** `starte_mac.command` doppelklicken (beim ersten Mal ggf. Rechtsklick, Öffnen).
3. Beim ersten Start werden die nötigen Pakete installiert (Internet nötig, einige Minuten). Danach öffnet sich der Browser.

Die 3D-Ansicht (three.js) ist in `vergleich_app.py` eingebettet, `vergleich_app.py` und `vergleiche_staende.py` genügen also. Liegt der Ordner `web` daneben, werden dessen Dateien verwendet (zum Bearbeiten; danach `python vergleich_app.py --einbetten`).

Manuell: `python -m pip install -r requirements.txt` und `python vergleich_app.py`.
Kommandozeile ohne Oberfläche: `python vergleiche_staende.py A.ifc B.ifc` (englische Ausgabe mit `--en`).

## Ausprobieren mit Testmodellen

Im Ordner `testmodelle` liegen zwei synthetische Pfosten-Riegel-Fassaden (IFC4): Stand A mit 2 Geschossen und 6 Feldern à 1,50 m, Stand B mit 3 Geschossen und 7 Feldern à 1,20 m. Erwartetes Ergebnis mit der Voreinstellung: 62 → 108 Elemente, 14 unverändert, 94 zugefügt, 48 entfallen, Fassadenfläche 65,16 → 91,26 m².

## Getestet mit

Python 3.13, IfcOpenShell 0.9.0, pandas 3.0, openpyxl 3.1 unter Linux. Die Startskripte für Windows und macOS sind noch nicht auf echten Rechnern geprüft.

## Ordner

- `vergleich_app.py` Oberfläche im Browser, `vergleiche_staende.py` Rechenkern und Kommandozeile
- `web/` Quelldateien der 3D-Ansicht (three.js, lokal), in `vergleich_app.py` eingebettet
- `testmodelle/` Testdaten
- `docs/screenshots/` Bilder der Oberfläche

## Datenschutz

Die Dateien werden nur an das Programm auf diesem Rechner übertragen (Adresse 127.0.0.1) und beim Beenden aus dem temporären Ordner gelöscht. Nichts wird ins Internet gesendet.

## Bedienung

Oben rechts lässt sich die Sprache umschalten (DE/EN). Die Wahl gilt auch für die Excel- und die BCF-Datei; nach einem Vergleich werden beide ohne erneutes Einlesen in der neuen Sprache erzeugt.

1. Stand A und Stand B wählen, „Dateien einlesen“.
2. Komponenten (IFC-Klassen) wählen. Voreinstellung: IfcPlate, IfcMember, IfcWindow, IfcDoor.
3. Vergleichsfelder wählen. Voreinstellung: Klasse, Typ, Geschoss, Fläche, Länge, Maße. Optional: Lage, PredefinedType, ObjectType, Material, übergeordnetes Element und beliebige Eigenschaften aus Property- und Quantity-Sets.
   Genauigkeit einstellen: Längen, Maße und Lage 1, 2, 5, 10, 20 oder 50 mm (Voreinstellung 1 mm), Flächen 0,001, 0,01, 0,1 oder 1 m² (Voreinstellung 0,001 m²). Die Werte werden vor dem Vergleich auf diese Schritte gerundet; gröber gestellt gelten kleine Abweichungen als gleich.
4. „Vergleichen“. Das Ergebnis lässt sich als Excel-Datei laden. Das Blatt „Hinweise“ nennt Auffälligkeiten in den Daten, das Blatt „Einstellungen“ die verwendeten Optionen und Versionen.
5. Die 3D-Ansicht unter dem Ergebnis zeigt die Änderungen im Modell (siehe unten).
6. Zusätzlich lässt sich eine BCF-Datei laden (siehe unten), um die Elemente einer Zeile in einem BIM-Programm zu sehen.

## 3D-Ansicht in der App

Nach „Vergleichen“ berechnet das Programm die Geometrie beider Stände (IfcOpenShell) und zeigt sie im Browser an (three.js, mitgeliefert, nichts wird aus dem Internet geladen).

- Ohne gewählte Zeile sind alle Änderungen gefärbt: entfallen rot (in Stand A), zugefügt grün (in Stand B). Der Rest ist halbtransparent.
- Klick auf eine Zeile der Änderungen färbt nur deren Elemente und zoomt darauf. Nochmals klicken oder „Alle Änderungen“ hebt die Auswahl auf.
- Umschalten: „Stand A“, „Stand B“ oder „A und B überlagert“. Überlagert bildet Stand B den Hintergrund, aus Stand A erscheinen nur die markierten Elemente. Hat die gewählte Zeile im gezeigten Stand keine Elemente (nur zugefügt oder nur entfallen), erscheint ein Hinweis mit Knopf zum passenden Stand.
- Klick auf ein Element zeigt GlobalId, Tag, Klasse, Typ, Geschoss und die Zeile(n), zu denen es gehört.
- Maus: links drehen, rechts verschieben, Rad zoomen. „Auf Auswahl zoomen“ und „Alles zeigen“ richten die Kamera aus.

Gezeigt werden alle Bauteile (nicht nur die gewählten Klassen) als Umgebung, ohne Öffnungen. Die Farben sind nach Klasse vereinfacht, Materialfarben aus dem Modell werden nicht übernommen. Wie in der BCF-Datei sind alle Elemente mit dem Fingerabdruck der Zeile markiert.

## Änderungen im Modell zeigen (BCF)

Die Datei `staendevergleich.bcfzip` (BCF 2.1, offener Standard von buildingSMART) enthält ein Thema je Zeile der Änderungen, mit derselben Nummer. Sie lässt sich in BCF-fähigen Viewern und BIM-Programmen öffnen, z. B. Bonsai, Revit (mit BCF-Erweiterung), Archicad, Solibri oder BIMcollab Zoom.

1. Das im Thema genannte Modell laden: Stand B für zugefügte, Stand A für entfallene Elemente.
2. Die BCF-Datei öffnen und ein Thema wählen. Die Elemente der Zeile werden markiert, eingefärbt (A rot, B grün) und herangezoomt.
3. Ein Thema hat bis zu zwei Ansichten: zuerst den Stand mit mehr Elementen, dann den anderen. Jede Ansicht passt nur zu ihrem Modell.

Die Kamera blickt schräg auf den Hüllquader der markierten Elemente. Wie genau sie übernommen wird, hängt vom Programm ab. Ohne Geometriefelder (Maße, Lage) im Vergleich zielt sie nur auf die Ursprünge der Elemente.
Auf der Kommandozeile wird die BCF-Datei neben der Excel-Datei geschrieben.

## Vorhangfassaden

Eine IfcCurtainWall besteht meist aus Teilen (IfcPlate, IfcMember). Dann diese Teile vergleichen und IfcCurtainWall abwählen, sonst werden Flächen und Längen doppelt gezählt. Teile ohne eigenes Geschoss übernehmen das Geschoss der Vorhangfassade.

## Grenzen

- Einzelne Elemente werden nicht einander zugeordnet, nur Anzahlen je Fingerabdruck verglichen.
- Die Maße stammen aus einem am Bauteil ausgerichteten Hüllquader (Hauptachsen der Geometrie). Ein im IFC leicht gedrehtes Profil wird so nicht zu breit gemessen. Bei unregelmäßigen Formen können die Achsen trotzdem abweichen.
- Fehlen Mengen im IFC, werden Fläche (Platten) und Länge (Stäbe) aus diesem Hüllquader abgeleitet. Das ist nur bei einfachen Formen genau.
- Bei Stäben (IfcMember, Pfosten und Riegel) ist die Fläche immer die Ansichtsfläche: schmalere Querschnittsseite × Länge.
- Die Fassadenfläche im Ergebnis ist die Summe der Flächen aller verglichenen Teile (Platten, Fenster, Türen, Pfosten und Riegel). Eine mitgewählte IfcCurtainWall zählt nicht doppelt.
- Status je Zeile der Änderungen: Neu, Entfallen oder Anzahl geändert (gleiche Eigenschaften, andere Stückzahl).
- Gerundet wird auf die gewählte Genauigkeit (Voreinstellung 1 mm bzw. 0,001 m²). Liegt ein Wert knapp an einer Rundungsgrenze, kann eine winzige Abweichung trotzdem als Änderung erscheinen. Die drei Maße werden der Größe nach sortiert verglichen.
- Die Kommandozeile verwendet immer die Voreinstellung der Genauigkeit.
- Das Format .ifczip wird nicht unterstützt.
- 3D-Ansicht: Große Modelle (viele tausend Bauteile) brauchen beim ersten Anzeigen einige Sekunden und Arbeitsspeicher im Browser. Ab 15.000 Bauteilen je Stand werden keine Kanten gezeichnet. Der Browser muss WebGL beherrschen (alle aktuellen Browser).
- In der BCF-Datei sind alle Elemente mit dem Fingerabdruck der Zeile markiert, nicht nur die tatsächlich neuen oder entfernten (keine Einzelzuordnung). Bei 8 statt 7 gleichen Pfosten sind also alle 8 markiert.

## Probleme melden

Bei Fehlern steht eine Meldung im Browser. Der Knopf „Fehlerbericht kopieren“ enthält Versionen und Fehlertext, keine Modellinhalte. Ein Protokoll liegt in `ifc_vergleich_protokoll.log` im Benutzerordner.

## Fremde Bestandteile

Die 3D-Ansicht nutzt three.js 0.170.0 (MIT-Lizenz, © three.js authors), Lizenztext in `web/three_LICENSE.txt` und am Ende von `vergleich_app.py`.
