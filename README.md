# OneNote Schnellbausteine

**Entwicklungsstand: Version 1.0 (unveröffentlichter Testkandidat)**
von **Stefan Malter | Malter365.de**

OneNote Schnellbausteine ist ein bewusst kleines, lokales COM-Add-in für **OneNote
Desktop unter Windows** (Microsoft 365 bzw. OneNote 2016). Markierte
OneNote-Inhalte lassen sich als benannte Bausteine speichern und später über das
Menüband auf der Registerkarte **Einfügen** an der Cursorposition wieder einfügen.

Das Projekt ist eine eigenständige Implementierung. Die Architektur orientiert
sich an den öffentlich dokumentierten Mustern von
[OneMore](https://github.com/stevencohn/OneMore) (MPL-2.0), enthält aber keinen
kopierten OneMore-Quellcode.

> [!CAUTION]
> **`v0.1.0-preview.1` ist zurückgezogen und darf nicht installiert werden.**
> Diese Version konnte OneNote beim Start blockieren. Falls sie noch installiert
> ist, OneNote schließen und das datenbewahrende
> [`Recover-Schnellbausteine.ps1`](installer/Recover-Schnellbausteine.ps1)
> ausführen oder die App nach einem Windows-Neustart normal deinstallieren.
> Gespeicherte Bausteine unter `%LOCALAPPDATA%\Schnellbausteine\Data` werden
> dabei nicht gelöscht.

## Installationsstatus

> [!CAUTION]
> **Beta 0.2.5 vorerst nicht zum Einfügen verwenden.** Ein Tester meldet, dass
> nach dem Einfügen auch vorhandene Originalzeichnungen ihre Rainbow-Farbe
> verlieren. Der bisherige XML-Pfad schreibt die gesamte Seite zurück.
> Der noch unveröffentlichte Stand schreibt nur den eindeutig identifizierten
> Ziel-Textcontainer und neue Formatdefinitionen zurück. Andere Seitenobjekte
> werden nicht zurückgesendet. Freihand-Bausteine und das Einfügen auf Seiten
> mit Freihand bleiben vollständig gesperrt.
> Diese Änderungen sind im veröffentlichten Installer nicht enthalten und
> stellen keine Reparatur der Ink-Darstellung dar.
> Zudem blockiert Microsoft Defender den veröffentlichten Installer als
> `Program:Win32/Contebrew.A!ml`. Die Erkennung ist nicht geklärt;
> Schutzmaßnahmen nicht umgehen und den Installer nicht weitergeben.

> [!IMPORTANT]
> Bitte wichtige OneNote-Notizbücher wie gewohnt synchronisieren bzw. sichern.

Derzeit ist **kein Installer zur Nutzung oder Weitergabe empfohlen**. Die
Version 1.0 ist noch nicht veröffentlicht und muss erst in
OneNote validiert werden. Die Defender-Erkennung ist ebenfalls ungeklärt.

Das vorhandene Setup ist für 32- und 64-Bit-OneNote ausgelegt und installiert
für das aktuelle Windows-Konto. Version 1.0 ist damit noch nicht
für die Verteilung freigegeben.

**Voraussetzungen:** Windows 10/11, .NET Framework 4.8 und OneNote Desktop aus
Microsoft 365 oder OneNote 2016. ARM64 ist im MVP nicht enthalten.

Die Deinstallation erfolgt wie bei anderen Windows-Programmen unter
**Einstellungen > Apps > Installierte Apps > OneNote Schnellbausteine**.
Gespeicherte Schnellbausteine unter
`%LOCALAPPDATA%\Schnellbausteine\Data` bleiben bei der Deinstallation
standardmäßig erhalten.

Diese Version hat kein Ablaufdatum und sperrt ihre Funktionen nicht zeitgesteuert.
Lokale Schnellbausteine werden durch Upgrade oder Deinstallation nicht gelöscht.

> Die Vorabversion ist noch nicht digital signiert. Die fehlende Signatur ist
> keine Erklärung oder Entwarnung für die aktuelle Defender-Erkennung.

## Bedienung

Der noch unveröffentlichte Stand unterstützt Text, Listen, Tabellen und Bilder,
einschließlich mehrerer Tabellen und dazwischen ausgewählter Inhalte innerhalb
eines Textcontainers. Verschachtelte Tabellen und Auswahlen über mehrere
Textcontainer werden beim gemeinsamen Speichern abgelehnt. Vor dem
Namensdialog wird die Seitenstruktur einschließlich Auswahlmarkierungen
(`piSelection`) aufgenommen. Erkannte ausgewählte Freihandzeichnungen und
eingebettete Dateien werden sichtbar abgelehnt. Nach der Extraktion wird das
Fragment zusätzlich auf unterstützte Inhaltsstrukturen geprüft.
Die Auswahl wird nach dem Dialog nicht erneut gelesen.

1. Text, eine Liste, eine Tabelle oder ein Bild auf einer OneNote-Seite markieren.
2. Im Kontextmenü von Text oder Outline-Handle
   **Als Schnellbaustein speichern...** wählen und einen eindeutigen Namen
   eingeben. Bei Namenskonflikten wird explizit nachgefragt, ob überschrieben
   oder ein anderer Name verwendet werden soll.
3. Im Register **Einfügen** in der Gruppe **Malter365.de** auf
   **Schnellbausteine** klicken und den gewünschten,
   alphabetisch sortierten direkten nativen Office-Menüeintrag wählen. Unter der
   nativen Trennlinie öffnet **Schnellbausteine verwalten** die bestehende
   Verwaltung zum Umbenennen oder Löschen nach Bestätigung.

Beim Einfügen ersetzt ein Baustein markierten Text wie in Word. Reine
Textfragmente werden direkt in den Lauf eingefügt. Blöcke wie Listen,
Tabellen, Bilder oder mehrere Absätze teilen den aktuellen Absatz und
werden dazwischen eingesetzt. Bei einem technisch nicht eindeutig teilbaren
Cursor in Hyperlink- oder MathML-Inhalt wird der Baustein hinter dem betroffenen
Absatz eingefügt; der Spezialinhalt bleibt unverändert. Nach dem Klick auf einen
Menüeintrag liest der verzögerte STA-Einfügepfad die Seite einschließlich
`piBinaryDataSelection`. Fehlt die Cursor- oder Auswahlmarkierung oder ist sie
mehrdeutig, bricht das Add-in sichtbar ab, statt an einer geratenen
Outline-Position einzufügen.

Der unveröffentlichte Einfügepfad arbeitet auf einer Kopie der gelesenen Seite.
An OneNote werden ausschließlich der vollständige geänderte Ziel-Outline mit
seiner bestehenden `objectID`, neue Formatdefinitionen und die im Zielcontainer
referenzierten bestehenden `TagDef`-Definitionen unverändert gesendet.
Ob dies den gemeldeten Fehler bei Kategorien behebt, ist in OneNote noch nicht
geprüft. Unveränderte Originalzeichnungen, Bilder, Titel, andere Outlines und
unbekannte Seitendaten bleiben außerhalb dieses Updates. Änderungen außerhalb
des Zielcontainers, fehlende oder doppelte Objekt-IDs sowie Änderungen an
bestehenden Formatdefinitionen führen zum sichtbaren Abbruch. OneNotes
Änderungszeitpunkt-Prüfung bleibt aktiv. Dieser Pfad ist automatisiert am
COM-Adapter geprüft, aber noch nicht im realen OneNote validiert.

Menü, Tastatursteuerung, Escape und Click-away werden vollständig von Office
bereitgestellt; das Add-in öffnet keine eigene Popup-Oberfläche.

Ist der Ziel-Textcontainer schmaler als der gespeicherte Baustein, verbreitert das
Add-in nur diesen Container auf die gespeicherte Mindestbreite. Breitere Container
werden niemals verkleinert; Höhe, Position und andere Outlines bleiben unverändert.

## Gespeicherte Daten

Alle Daten bleiben lokal unter:

```text
%LOCALAPPDATA%\Schnellbausteine\Data
```

`catalog.json` enthält nur versionierte Metadaten. Jeder Baustein liegt unter
einer zufälligen ID als eigene XML-Datei in `snippets`; Namen werden nie als
Dateinamen verwendet. Schreibvorgänge erfolgen über eine temporäre Datei im
gleichen Verzeichnis und anschließendes atomisches Ersetzen. OneNote-`TagDef`-
und `QuickStyleDef`-Abhängigkeiten werden mitgespeichert und beim Einfügen auf
die Zielseite abgebildet. Bilder werden als Base64 gespeichert. Alte Bausteine
mit nicht unterstützten Inhalten bleiben auf der Festplatte und können verwaltet
oder gelöscht werden, werden aber nicht eingefügt.

## Einschränkungen

- Nach dem Einfügen kann ein Klick auf die OneNote-Seite erforderlich sein, bevor
  direkt weitergetippt werden kann.
- Nur OneNote Desktop für Windows; nicht OneNote im Web, macOS oder die alte
  Windows-10-Store-App.
- Keine Cloud-Synchronisierung, Kategorien, KI, Vorlagen oder Platzhalter.
- Text, Listen, Tabellen und Bilder sind vorgesehen; ihre Verwendung muss im
  aktuellen Stand noch in OneNote geprüft werden. Eingebettete Dateien,
  Freihand und unbekannte Fragmentstrukturen werden sichtbar abgelehnt.
- Das gemeinsame Speichern mehrerer Tabellen einschließlich ausgewähltem Text
  ist automatisiert geprüft, aber noch nicht im realen OneNote bestätigt.
- Tester melden für Beta 0.2.5 weiterhin falsche Anordnung zusammengesetzter
  Zeichnungen und einfarbige Rainbow-Striche. Die XML-Roundtrip-Tests belegen
  keine originalgetreue Darstellung in OneNote; diese Fehler sind noch offen.
- Als Schutz vor Farbverlust verweigert der unveröffentlichte Add-in-Stand
  das Einfügen, sobald die gelesene Zielseite oder der Baustein
  `InkDrawing` enthält. Der Schutz setzt voraus, dass OneNote die vorhandenen
  Freihandobjekte im Seitenexport meldet; die reale Validierung steht noch aus.
- Hyperlink-/MathML-Spezialcursor werden absichtlich nur an einer sicheren
  Absatzgrenze behandelt, damit kein Inhalt verloren geht.

## Troubleshooting

- **Setup findet OneNote nicht:** Nur die klassische Desktop-Ausgabe wird
  unterstützt. OneNote einmal starten, wieder vollständig schließen und Setup
  erneut ausführen.
- **Setup meldet, OneNote sei geöffnet:** Auch minimierte OneNote-Fenster
  schließen. Im Task-Manager darf kein `ONENOTE.EXE` mehr laufen.
- **Add-in fehlt:** OneNote neu starten und unter
  `Datei > Optionen > Add-Ins` nachsehen. Bei deaktivierten Elementen
  **Schnellbausteine** wieder aktivieren.
- **LoadBehavior wird 2:** Setup erneut ausführen und
  `%LOCALAPPDATA%\Schnellbausteine\addin.log` prüfen.
- **OneNote reagiert nach einem Befehl nicht:** OneNote vollständig schließen und
  neu starten. Bleibt das Problem bestehen, bitte ein
  [GitHub-Issue](https://github.com/stm1978/onenote-schnellbausteine/issues) erstellen.
- **Baustein wird abgelehnt:** Diese Variante verwendet keine gespeicherten
  Bausteine mit Freihand, eingebetteten Dateien oder unbekannten Objekten.
  Ihre Dateien bleiben erhalten und können in der Verwaltung gelöscht werden.
- **OneNote meldet beim Einfügen `0x80042001`:** Im Log steht unter
  `onenote.insert.invalid-xml` eine begrenzte Strukturauswertung des
  versuchten Updates. Sie enthält keine Notiztexte, Bilddaten, Objekt-IDs
  oder Attributwerte. Das übrige Log kann andere Diagnosedaten wie Dateipfade
  und Fehlermeldungen enthalten und sollte vor einer Weitergabe geprüft werden.
- **Defekter Katalog:** `catalog.json` wird nicht still verworfen. Die
  Fehlermeldung und `addin.log` nennen den betroffenen Pfad; die einzelnen
  Fragmentdateien bleiben erhalten.

## Entwicklung

Zum Bauen werden Visual Studio 2022 Build Tools mit
**.NET-Desktopentwicklung**, .NET Framework 4.8, PowerShell 5.1+ und die mit
OneNote installierten Office-PIAs benötigt.

Setup installiert die offizielle Microsoft-OneNote-PIA lokal neben dem Add-in.
Dadurch verwendet der COM-Zugriff konkrete PIA-Interfaces statt dynamischer
Dispatch-Bindung.

```powershell
.\test.ps1 -Configuration Release -Platform x86
.\test.ps1 -Configuration Release -Platform x64
.\installer\Build-Setup.ps1 -Version 1.0.0
.\tests\Test-OneNoteStartup.ps1 `
    -SetupPath .\artifacts\setup\OneNote-Schnellbausteine-Setup-1.0.exe
```

Die Build-Ausgaben liegen unter `artifacts\<Plattform>\<Konfiguration>`, Setup
unter `artifacts\setup`. `Build-Setup.ps1` lädt den offiziell veröffentlichten,
per SHA-256 fixierten Inno-Setup-Compiler 7.0.2 und baut reproduzierbar beide
Bitnesses in eine EXE. Die GitHub-Actions-Pipeline führt beide Testsuiten sowie
stille Installations-, Managed-Add-in-/Ribbon-, Registry-, Upgrade- und
Deinstallationstests aus. Der saubere GitHub-Windows-Runner enthält kein Office
und kann deshalb keinen echten OneNote- oder Office-COM-Hosttest ersetzen. Der
vollständige DllHost-Lifecycle läuft lokal standardmäßig in `Test-Setup.ps1`;
`Test-OneNoteStartup.ps1` ist der zusätzliche Regressionstest mit einem
tatsächlich installierten OneNote Desktop. OneNote muss davor vollständig
geschlossen sein. Bei einem Tag `v*` wird Setup automatisch an ein GitHub
Release angehängt.

Die automatisierten XML-Roundtrip-Tests prüfen die Bewahrung der Ink-Daten und
Rendering-Metadaten sowie die relative Position mehrerer Striche. Ein echter
OneNote-Desktop-Test ist davon nicht ersetzt: Regenbogenstift-Darstellung und
räumliche Positionierung müssen in OneNote manuell validiert werden.

Die PowerShell-Skripte bleiben als Entwickler-Fallback verfügbar:

```powershell
.\installer\Install.ps1 -Platform x64 -Configuration Release
.\installer\Uninstall.ps1 -Platform x64
```

## Architektur

- `Schnellbausteine.Core`: Repository, atomare Persistenz und OneNote-XML-Logik
- `Schnellbausteine.AddIn`: COM-Lebenszyklus, Ribbon, OneNote-PIA und WinForms
- `Schnellbausteine.Tests`: unabhängig ausführbare Unit-Tests
- `installer/Schnellbausteine.iss`: universelles deutsches Inno Setup

Das Add-in nutzt `IDTExtensibility2`, `Microsoft.Office.Core.IRibbonExtensibility`,
Ribbon Custom UI `2009/07` und OneNote XML `XMLSchema.xs2013`. COM-Objekte werden
pro Aktion erzeugt und explizit freigegeben; das von `OnConnection` gelieferte
Application-Objekt wird nicht dauerhaft gehalten. Ribbon-Aktionen geben sofort
an OneNote zurück. OneNote-COM-Aufrufe und WinForms-Dialoge laufen anschließend
auf einem eigenen STA-Thread mit Windows-Message-Pump; Dialoge gehören dabei zum
aktiven OneNote-Hauptfenster. Das Control **Schnellbausteine** in der Gruppe
**Malter365.de** auf der eingebauten Registerkarte **Einfügen** und die gleichnamigen
Untermenüs in den Text-, Outline-,
Freihand- und Lasso-Kontextmenüs sind native Office-`dynamicMenu`-Controls. Ihr
Inhalt besteht direkt aus alphabetisch sortierten nativen Buttons, einer nativen
Trennlinie und dem abschließenden Manage-Button. Jedes geöffnete Menü besitzt
einen eigenen Snapshot; ein Refresh einer anderen Oberfläche macht seine zufälligen
Item-IDs nicht ungültig. Save, Rename und Delete invalidieren alle Snapshots.
Der synchrone `getContent`-Callback greift nur auf das lokale Repository zu und
erzeugt kein OneNote-COM-Objekt. Erst `button.onAction` stellt den Insert
nach Callback-Rückkehr auf den STA-Dispatcher und liest dort die aktuelle Seite
mit `piBinaryDataSelection`.
Der dabei erfasste `lastModifiedTime`-Wert verhindert, dass zwischenzeitliche
Änderungen aus einem anderen Fenster oder durch Synchronisierung überschrieben
werden; in diesem Fall bricht OneNote das Update sichtbar ab. Das aktualisierte
XML enthält einen validierten leeren `one:T selected="all"`-Cursoranker direkt
nach dem eingefügten Inhalt. Nach einem erfolgreichen Update aktiviert das
Add-in nur noch best-effort das zuvor erfasste OneNote-Hauptfenster. Es verwendet
bewusst keine `NavigateTo`-Editornavigation, da OneNote dabei nach einem Insert
abstürzen kann. Solange OneNote keine sichere Editorfokus-API bereitstellt, kann
zum sofortigen Weitertippen nach einem Ribbon-Insert weiterhin ein Klick auf die
Seite erforderlich sein. Die Containerverbreiterung ändert ausschließlich die
Breite und stellt keinen Editorfokus her. Ein Aktivierungsfehler wird ausschließlich
protokolliert und blockiert den erfolgreichen Insert nicht durch einen modalen
Hinweis.
Damit folgt der Einfügepfad wie OneMores öffentlich beschriebenes
`SelectionRange`-/`PageEditor.InsertOrReplace`-Muster einer expliziten
Selection-Range statt einer globalen Outline-Suche, ohne OneMore-Code zu
übernehmen.

Beim Erfassen von Freihand werden die seitenbezogenen Ink-Positionen in ein
gemeinsames relatives Koordinatensystem überführt und beim Einfügen gemeinsam
am Ziel-Outline verankert. Die Ink-Binärdaten und Rendering-XML bleiben dabei
erhalten. Die tatsächliche Darstellung des Regenbogenstifts und die Positionen
der Striche müssen zusätzlich in OneNote manuell geprüft werden.

### Experimenteller OneNote-Realtest

1. Cursor an eine klar erkennbare Stelle innerhalb eines Text-Outlines setzen,
   Menü öffnen, einen Baustein anklicken und Position sowie Selection-Diagnose
   prüfen.
2. Den Test in einem zweiten Outline wiederholen und bestätigen, dass niemals in
   das erste Outline oder eine andere Position eingefügt wird.
3. **Schnellbausteine verwalten** öffnen, Bausteine umbenennen und löschen sowie
   einen neuen Baustein speichern; nach jedem CRUD-Vorgang die aktualisierte,
   alphabetischen Menüeinträge und den deaktivierten Leerzustand prüfen.
4. Ganze Tabelle, vollständige Zeilen, vollständige Spalten und einen
   zusammenhängenden rechteckigen Zellbereich jeweils speichern und an einem
   Text- sowie Zellanker einfügen; Struktur, Zellformatierung, Inhalte, Bilder,
   Tags und Spaltenbreiten vergleichen.
5. Je eine vollständige Stift-, Maus- und Lasso-Auswahl speichern und wieder
   einfügen. Für jede Auswahl Typ und Anzahl der gelieferten `InkDrawing`-Objekte
   sowie Binärlänge und Hash vor und nach dem Roundtrip vergleichen.
6. Bei einer Lasso-Auswahl über Teilstriche ausdrücklich prüfen, ob OneNote
   eigenständige vollständige Binärdaten liefert. Ohne solchen Blob muss das
   Add-in ablehnen; ein Cropping einzelner Striche wird nicht behauptet.
