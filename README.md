# AR Charts+Diagrams

**Blocklayoutplanung direkt in Excel** – ein Excel-Add-In (XLAM, VBA) für Activity Relationship Charts, Activity Relationship Diagrams und Space Relationship Diagrams (Blocklayouts).

Version 2.04.3

![AR Charts+Diagrams](docs/ribbon.png)

AR Charts+Diagrams erweitert als Add-In die Funktionen von Excel, deshalb muss Microsoft Excel bereits auf Ihrem Computer lokal installiert sein. AR Charts+Diagrams ist NUR lauffähig auf dieser lokalen Windows-Version von Microsoft Excel.

Unterstützte Excel Versionen:
Excel 2013
Excel 2016
Excel 2019
Excel 2021
Excel 365

Die Online- bzw. Web-Version von Microsoft Excel wird nicht unterstützt. 
Eine Mac-Version ist nicht verfügbar.

![AR Charts+Diagrams](docs/funktion.png)

## Worum geht es?

In der konzeptionellen Phase der Layoutplanung entscheiden oft Klebezettel, Bauchgefühl und gefühlte Mehrheiten. **AR Charts+Diagrams** macht diesen Prozess strukturiert und nachvollziehbar: Beziehungen zwischen Fabrik-Objekten werden einmal sauber erfasst, im Team bewertet und Schritt für Schritt in Beziehungsdiagramme und maßstäbliche Blocklayouts überführt. Layoutvarianten lassen sich anschließend anhand von Kennzahlen objektiv vergleichen.

Alles läuft in Microsoft Excel. Es ist keine weitere Software erforderlich. Dadurch wird die Planungsphase gerade für Workshops extrem schnell.


## Funktionen

* **Activity Relationship Charts (ARC)** – automatisch aus einer einfachen Liste von Activities erzeugt. Die Bewertung der Nähebeziehungen erfolgt per paarweisem Vergleich, geführt über Dialogformulare, direkt im Chart oder per Datenimport.
* **Materialfluss und Wertstrom** – Beide lassen sich aus Von-Nach Tabellen übernehmen und in Diagrammen visualisieren: Einzeln oder parallel.
* **Activity Relationship Diagrams (ARD)** – Schritt-für-Schritt-geführte Erstellung eines Beziehungsdiagramms aus dem ARC oder Wertstrom, mit automatisch verbundenen Linien und verschiedenen Planungsrastern.
* **Space Relationship Diagrams (SRD) / Blocklayouts** – Umwandlung eines ARD in ein maßstäbliches Blocklayout (und zurück) durch Flächenabmessungen und Maßstab.
* **Planungsunterstützung** – Kreisdiagramme nach Schwerdtfeger sowie automatische Layouts (Single Row, Double Row, Force-directed-Layouts) als erste Anordnungsideen.
* **Varianten bewerten und vergleichen** – Kennzahlen wie *Layout Score*, *Flächenbedarf* und *Flächennutzung* für eine faktenbasierte Diskussion.
* **Workshop-tauglich** – Beziehungen lassen sich live gemeinsam bewerten, die Blocklayout-Entwicklung ist auch am Touch-Bildschirm möglich.
* **Native Excel-Elemente** – Erstelle Diagramme und Layouts bestehen aus normalen Excel-Formen und -Linien und sind mit allen Excel-Mitteln formatierbar. Die erzeugten Arbeitsmappen enthalten keine Makros und lassen sich problemlos weitergeben.
* **Datenschutz** – Alle Daten bleiben lokal in der jeweiligen Arbeitsmappe. Es werden keine Daten über das Internet übertragen oder in der Cloud gespeichert.


## Abgrenzung

AR Charts+Diagrams ist für die **konzeptionelle Phase** vor dem CAD gedacht:

* Es ist **kein CAD-Ersatz** und kein Detaillayout-Planungstool. Exakte Abmessungen und millimetergenaue Positionierung sind nicht das Ziel.
* Es arbeitet mit einfachen **Rechteck-Blöcken**.
* Es hilft dabei, gemeinsam optimale Anordnungen auf Basis von Beziehungen zu finden und Entscheidungen für die Detailplanung vorzubereiten.


## Projekt-Seite

Weitere Informationen gibt es auf meiner [Projekt-Seite](https://techpluscode.de/optimierung-mit-office/ar-charts-diagrams).
Dort befinden sich:

* Ein [Beispiel-Projekt](https://techpluscode.de/optimierung-mit-office/add-in-ar-charts-diagrams-beispiel-projekt) für eine komplette Fabrikplanung zum Download
* Komplettes [Download-Paket](https://techpluscode.de/optimierung-mit-office/optimierung-mit-office-download-arcd/) mit Vorlagen für Planungsraster, eine vollständige Dokumentation zur direkten Integration in das Tool und einer Installationsanleitung



## Weitere Dateien im Download-Paket (nicht in diesem Repository)

Das vollständige Paket enthält zusätzlich:

* Dokumentation in Deutsch und Englisch
* `Planungsraster Vorlagen.xlsx` – erweiterbare Vorlagen für Planungsraster
* `Beispielprojekt-204.xlsx` – Beispielprojekt zum Ausprobieren
* `Liesmich.txt` – erste Informationen zur Installation

Dieses Paket sowie die Dokumentation sind auf meiner Website erhältlich:
👉 [**Download AR Charts+Diagrams**](https://techpluscode.de/optimierung-mit-office/optimierung-mit-office-download-arcd/)

## Dokumentation

Die Dokumentation wird nicht über GitHub bereitgestellt, sondern ist Teil des Download-Pakets auf [techpluscode.de](https://techpluscode.de/optimierung-mit-office/optimierung-mit-office-download-arcd/). Weitere Informationen:

* [Produktseite AR Charts+Diagrams](https://techpluscode.de/optimierung-mit-office/ar-charts-diagrams/)
* [Beispielprojekt](https://techpluscode.de/optimierung-mit-office/add-in-ar-charts-diagrams-beispiel-projekt/)
* [Blogartikel zu AR Charts+Diagrams](https://techpluscode.de/tag/ar-chartsdiagrams/)

## Mitmachen

Fehler gefunden oder eine Idee für eine neue Funktion? Gerne:

* ein [Issue](../../issues) eröffnen (bitte mit Excel-Version, Windows-Version und einer kurzen Beschreibung der Schritte zur Reproduktion),
* oder einen Pull Request einreichen. Bitte beschreibe kurz, was geändert wurde und warum.

> \\\*\\\*Hinweis zum VBA-Quellcode:\\\*\\\* Der Code liegt als exportierte Moduldateien (`.bas`, `.cls`, `.frm`) im Ordner `src/` vor. Änderungen können direkt an diesen Dateien vorgenommen und im VBA-Editor von Excel (\\\*Datei → Importieren\\\*) in eine Arbeitsmappe bzw. ein Add-In übernommen werden.


## Schnellstart

1. Lade das Beispielprojekt `Beispielprojekt-204.xlsx` und öffne es mit aktiviertem Add-In.
2. Erfasse deine Activities (Fabrik-Objekte) in einer einfachen Liste, oder importiere sie aus einer Von-Nach-Tabelle.
3. Erzeuge das **Activity Relationship Chart** und bewerte die Beziehungen.
4. Erstelle daraus ein **Activity Relationship Diagram** und 
5. Danach ein **Space Relationship Diagram** (Blocklayout).
6. Vergleiche deine Varianten über die Kennzahlen (Layout Score, Flächenbedarf, Flächennutzung).


## Autor

**Thomas Angielsky** – [techpluscode.de](https://techpluscode.de) · [GitHub](https://github.com/tangielsky)


------------------------------------------------------------------------------------------------------------------

**AR Charts+Diagrams** is a free Excel Add-in (XLAM, VBA) for block layout planning. It creates Activity Relationship Charts, guides you step by step to Activity Relationship Diagrams, and converts them into scaled Space Relationship Diagrams (block layouts). Layout variants can be compared using the Layout Score, area demand and area utilization.

English language support is available. Install Add-In and setup language by ribbon menu: AR Document -> Sprache / Language

* Windows only, Excel 2013 – 365 (desktop). No web or Mac version.
* All data stays local in your workbook. Nothing is sent to the web or the cloud.
* Documentation (DE/EN), example project and planning grid templates are part of the download package at [techpluscode.de](https://techpluscode.de/optimierung-mit-office/optimierung-mit-office-download-arcd/).

**Not a CAD replacement:** the tool targets the conceptual phase and works with simple rectangular blocks.

</details>


