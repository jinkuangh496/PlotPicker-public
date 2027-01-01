# PlotPicker 1.0.0 · Handbuch

> In 1.0.0 ziehen Sie ein Bild ins Fenster und starten die Erkennung. Prüfen Sie die Datenreihen am Original, korrigieren Sie bei Bedarf und exportieren Sie die Daten. Die frühere kombinierte Aktion erfolgt jetzt in zwei Schritten. Stapelaufträge exportieren automatisch. F1 öffnet die Hilfe.

[简体中文](guide-zh-CN.md) · [繁體中文](guide-zh-TW.md) · [English](guide-en.md) · [日本語](guide-ja.md) · [한국어](guide-ko.md) · **Deutsch** · [Français](guide-fr.md) · [Español](guide-es.md) · [Português (Brasil)](guide-pt-BR.md) · [Русский](guide-ru.md)

[PlotPicker](../README.md) · [Herunterladen · Windows x64](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v1.0.0) · [SHA-256](../README.md#install)

Lesen Sie Werte aus Diagrammen in Bildern und PDFs ab. Vergleichen Sie die Kurven in Excel mit dem Original.

**[05a · Ersten Punkt bestimmen](#first)** · [Autoexport](#guide) · [Excel, TXT, DAT](#export)

Speichern Sie Ihre Arbeit und beenden Sie PlotPicker. Starten Sie die EXE direkt oder entpacken Sie zuerst das vollständige ZIP-Archiv. Das Setup schlägt die Windows-Anzeigesprache vor. F1 öffnet die Hilfe in der gewählten Sprache.

[Vom Diagramm zur Datentabelle](#intro) · [Sprache wechseln und Hilfe öffnen](#language) · [Arbeitsbereich und Autoexport nach Excel](#guide) · [Schräge Fotos entzerren und Kopien speichern](#photos) · [Suchbereich bei der Erkennung wählen](#recognition-precision) · [Verdeckte Punkte in mehreren Teilbildern prüfen](#overlap) · [Diagrammtypen, Heatmaps und Python](#graphs) · [Säulen, Balken und zweite Achsen](#bars) · [Ergebnisse prüfen und Änderungen wiederherstellen](#review) · [Abbildungen aus PDF, Word und WPS extrahieren](#document-batch) · [Projekt, Entwurf und Projektablage](#library) · [Modell und Datenfreigabe im Assistenten](#assistant) · [WorkBuddy, Codex und PowerShell anbinden](#automation) · [Gesamtbild und beide Y-Achsen prüfen](#whole) · [Datumswerte, Spannungsskalen und verdeckte Symbole](#readings) · [Erster Messpunkt mit 05a](#first) · [Kurvenäste verfolgen und Lücken erkennen](#journey) · [Optionale Bildhilfe und lokale Modelle](#vision) · [Schnellauswahl und einzelne PDF-Seiten](#literature) · [Bilder importieren und Projekte wechseln](#files)

[Achsen automatisch lesen oder manuell kalibrieren](#axes) · [Fünf Übungsbilder zur Kalibrierung](#scales) · [Innenliegende Achsen und mehrere Rahmen](#special)

[Legende, Fälle und Reihen zuordnen](#legend) · [Punkte setzen, ergänzen, ordnen und löschen](#pick) · [C14 erkennen und den Entwurf bestätigen](#auto) · [Kreuzungen und unterbrochene Linien korrigieren](#repair) · [Prognoselinien neu abtasten](#sample) · [Messung und Prognose vergleichen](#compare) · [Zwei Teilbilder gemeinsam auswerten](#multi) · [Zwei Diagramme bei gleichem q verbinden](#pair) · [Gleichfarbige CU-Kurven trennen und abtasten](#cu-density) · [Entscheidungen und fehlende Rückwege dokumentieren](#cu-active) · [Alternative Pfade, Extrempunkte und Neuberechnung](#cu-feedback)

[Excel, TXT und DAT exportieren](#export) · [Stapelverarbeitung mit PowerShell](#batch) · [Tastenkürzel und Aktivierung](#keys) · [Installation und Updates unter Windows x64](#updates) · [Fehler finden und Ergebnisse kontrollieren](#faq)

<a name="intro"></a>

## Vom Diagramm zur Datentabelle

PlotPicker liest Koordinaten aus zweidimensionalen Diagrammen. Eine **Reihe** umfasst die Messpunkte mit demselben Symbol oder die Punkte einer Kurve. Ein **Fall** verbindet Reihen aus demselben Versuch. Geben Sie beispielsweise den roten Kreisen und der roten Prognoselinie verschiedene Namen und ordnen Sie beiden den Fall VC zu. Durch die Kalibrierung werden aus Bildpixeln Achsenwerte.

Für eine schnelle Tabelle genügt oft der Autoexport. Für einzelne Messwerte üben Sie zuerst mit 05a. Bei mehreren Kurven lesen Sie die Achsen ein, prüfen die Legende und kontrollieren den Entwurf vor dem Export. Speichern Sie das bearbeitbare Projekt separat. Die Bildauflösung und die Strichbreite begrenzen die Genauigkeit. Die ursprünglichen Rechenschritte lassen sich aus einer Linie allein nicht erschließen.

<a name="language"></a>

## Sprache wechseln und Hilfe öffnen

**设置 → 语言 / Language → Deutsch**

Einstellungen → Sprache → Deutsch · Hilfe → Kurzhilfe

Das Setup schlägt die Windows-Anzeigesprache vor. F1 öffnet die Hilfe in der gewählten Sprache.

<a name="guide"></a>

## Arbeitsbereich und Autoexport nach Excel

Drücken Sie Ctrl+I und wählen Sie etwa eine PNG-, JPEG-, BMP-, TIFF-, WebP- oder GIF-Datei. Für den Autoexport gelten Grenzen von 160 MiB und 40 Millionen Pixeln. Klicken Sie auf **Autoexport**. PlotPicker liest das gesamte geladene Bild ohne Modellschlüssel neu ein. Für Ihre bereits korrigierten Punkte bestätigen Sie den Entwurf und verwenden Ctrl+E.

Öffnen Sie im Ergebnis zuerst **识图摘要** und prüfen Sie die Warnungen. Im Blatt **读数 1** stehen die Gruppen in Zeile 1, Felder und Einheiten in Zeile 2 und die Werte ab Zeile 3. Bei C14 erwarten Sie vier Fälle mit je zwei Reihen.

Die Ausgabe liegt beim Bild oder Projekt, bei eingefügten Bildern und geladenen Beispielen unter Dokumente\PlotPicker. Ein Klick auf den blauen Hinweis links unten führt zum nächsten Schritt. Unter **Mehr** finden Sie die Beispiele. Ziehen Sie an den Trennlinien, um die Seitenbereiche anzupassen.

<a name="photos"></a>

## Schräge Fotos entzerren und Kopien speichern

Fotografieren Sie eine Seite pro Aufnahme vor einem kontrastreichen Hintergrund. Lassen Sie alle vier Ecken und die Seitenränder sichtbar. Bei Ctrl+I oder beim Einfügen mit Ctrl+V prüft PlotPicker, ob sich die Perspektive und gekrümmte Ränder korrigieren lassen. Kontrollieren Sie vor der Kalibrierung die Ecken und mehrere bekannte Skalenabstände. Die Pixelkoordinaten u und v und das eingebettete Excel-Bild beziehen sich auf das entzerrte Bild. Fehlt ein Rand, laden Sie das Original mit Ctrl+Alt+I erneut.

Wählen Sie für einen Stapel bei Ctrl+I mehrere Bilder mit Ctrl oder Shift und geben Sie den Zielordner an. Prüfen Sie dort die nummerierten PNG-Kopien und die CSV-Liste mit Quelle, Ziel, Ergebnis und Hinweis. Der Stapel lässt Originale und Arbeitsbereich unverändert und ermittelt keine Messwerte.

<a name="recognition-precision"></a>

## Suchbereich bei der Erkennung wählen

Wählen Sie unter **Einstellungen** die Erkennungsgenauigkeit und starten Sie die Erkennung erneut. Vorhandene Ergebnisse bleiben erhalten. Die Automatik vergleicht je nach Schärfe mehrere Suchbereiche, meist 3, 4 und 5 Pixel, bei Bedarf auch 2, 6 oder 7 Pixel. Bei Gleichstand bevorzugt sie 3 Pixel.

Versuchen Sie 3 Pixel, wenn dicht benachbarte Kurven verwechselt werden. Bei fehlenden Punkten oder Restverzerrungen kann ein Bereich von 5 Pixeln helfen. Prüfen Sie die verwendeten Bereiche im Blatt **识图摘要** und vergleichen Sie die Wendestellen mit dem Original. Verschiedene Kurven können unterschiedliche Bereiche benötigen. Die Pixelzahl beschreibt den lokalen Suchbereich. Sie garantiert keine Fehlerschranke und legt die Dezimalstellen in Excel nicht fest.

<a name="overlap"></a>

## Verdeckte Punkte in mehreren Teilbildern prüfen

Importieren Sie zusammengehörige Teilbilder eines Versuchs mit vollständigen Achsen und Legenden als ein Bild. Beim Autoexport sucht PlotPicker nach gemeinsamen Größen, Farben und Symbolen. So kann ein klar ablesbarer Wert des Deviators q aus dem Spannungs-Dehnungs-Diagramm helfen, einen verdeckten Punkt im Spannungspfad einzugrenzen. Bei mehreren Ästen reicht das Sortieren nach q nicht aus.

Aktivieren Sie für den Excel-Export **Erfassungsmethode** und **Prüfhinweise**. Lesen Sie die Kommentare in gelben Zellen. Unterscheiden Sie zwischen sichtbaren Symbolrändern, aus anderen Größen berechneten Werten und Schätzungen aus Nachbarpunkten. Prüfen Sie bei abweichenden Punktzahlen zuerst, ob die Teilbilder gleich häufig abgetastet wurden. Bei Unklarheiten ziehen Sie die ursprüngliche Versuchstabelle heran.

<a name="graphs"></a>

## Diagrammtypen, Heatmaps und Python

Vergleichen Sie **重绘图表** mit **导入原图**. Prüfen Sie Einheiten, Achsenbrüche und Ausschnittsvergrößerungen. Fehlerbalken liefern Endwerte. Berechnen Sie den oberen Fehler als Obergrenze minus Mittelwert und den unteren als Mittelwert minus Untergrenze, wenn der Mittelpunkt den Mittelwert zeigt. Bei Polardiagrammen prüfen Sie Nullwinkel und Drehrichtung. Die drei Anteile im Dreiecksdiagramm sollten zusammen etwa 100 ergeben.

Wählen Sie für eine Heatmap unter **Einstellungen** zunächst **HD-Bild**. Prüfen Sie nach dem Autoexport auf **读数 1** die X-Werte in Zeile 2, die Y-Werte in Spalte A und den ersten Wert in B3. Exportieren Sie mit **Zellpixel** erneut, ändern Sie B3 und beobachten Sie Farbe und Zeilenprofil. Ctrl+Z macht die Änderung rückgängig.

Für eine separate Grafik kopieren Sie den angegebenen Bereich aus Spalte A von **Python 复原 1** einschließlich der Kommentare in die UTF-8-Datei plot.py. Führen Sie im selben Ordner aus

~~~powershell
python -m pip install -U numpy matplotlib
python plot.py
~~~

Das Skript enthält die exportierten Daten und speichert eine PNG-Datei mit Zeitstempel. Spätere Tabellenänderungen müssen Sie erneut exportieren.

<a name="bars"></a>

## Säulen, Balken und zweite Achsen

Wählen Sie bei klaren Skalen und gemeinsamer Grundlinie **Autoexport**. Jede Zeile entspricht einer Kategorie, jede Wertespalte einer Reihe. Aktivieren Sie vorher in den Excel-Exporteinstellungen **Erfassungsmethode**, um Messungen am Balkenende von abgelesenen Beschriftungen zu unterscheiden.

Prüfen Sie zum Beispiel, ob für 50, 300, 1000 und 3000 Durchläufe die aufgedruckten 7, 36, 123 und 332 Minuten erscheinen. Kontrollieren Sie besonders den kürzesten Balken und seinen Zellkommentar. Eine dicke Kontur kann die gemessene Länge verfälschen. Lassen Sie uneindeutige Werte leer. Bei einem kombinierten Diagramm öffnen Sie **重绘数据 1** und prüfen Sie, ob die Prozentlinie zur rechten Achse gehört. Excel kann 0,2 als 20 % darstellen.

<a name="review"></a>

## Ergebnisse prüfen und Änderungen wiederherstellen

Speichern Sie nach einem erfolgreichen Autoexport mit Ctrl+Alt+S eine Kopie samt Bild. Mit Ctrl+Alt+R laden Sie den letzten erfolgreichen Stand aus diesem Fenster zur Prüfung. Wählen Sie eine Tabellenzelle und prüfen Sie Quelle, Wert und die markierte Position im Bild. F4 führt zu Auffälligkeiten. Ctrl+PageDown und Ctrl+PageUp wechseln die Seite. Sichern Sie Änderungen mit Ctrl+S.

Ctrl+Alt+E exportiert nur nachvollziehbare, unveränderte und unauffällige Einzelbeobachtungen. Schätzungen und abgetastete Kurven fehlen dort. Bewahren Sie die vollständige Datei auf.

Bei Änderungen prüft PlotPicker etwa alle 30 Sekunden, ob eine lokale Sicherung erforderlich ist. Nach einem Absturz öffnen Sie mit Ctrl+Alt+O eine Kopie aus **Recovery**, prüfen den Zeitpunkt und speichern sie unter neuem Namen. Vorschauen, laufende Aufgaben und jüngste Änderungen können fehlen.

<a name="document-batch"></a>

## Abbildungen aus PDF, Word und WPS extrahieren

Wählen Sie unter **Assistent → Stapel** mit Ctrl mehrere Dokumente oder Bilder und einen beschreibbaren Zielordner. Der Vorgang läuft lokal ohne Modellkonto. Bei verbundener Ablage können Sie erfolgreiche Projekte zusätzlich aufnehmen. Ein Abbruch lässt fertige Dateien bestehen.

Fügen Sie zum Test C14 mit einer Bildunterschrift in eine DOCX-Datei ein. Prüfen Sie in der JSON-Liste Quelle, Seite, Nummer und Bildunterschrift. Kontrollieren Sie die XLSX-Datei und öffnen Sie vorhandene Entwürfe mit Ctrl+O. Vergleichen Sie bei reinen Tabellen die Werte mit dem eingebetteten Bild. Ein PDF kann Rasterbilder und Vektoren enthalten. Ältere DOC- oder WPS-Dateien benötigen eventuell einen lokalen Konverter. Bei fehlenden Bildern versuchen Sie DOCX, PDF oder einen hochauflösenden Ausschnitt einschließlich Achsen und Legende.

<a name="library"></a>

## Projekt, Entwurf und Projektablage

Speichern Sie bestätigte Arbeit mit **Ctrl+S** als .plotpicker oder mit **Ctrl+Shift+S** unter neuem Namen. Für einen noch ungeprüften Entwurf wählen Sie **Prüfen → Entwurf** und speichern eine .plotdraft-Datei. Erstellen Sie unter **Datei → Projekte → Neue Ablage** eine .plotlibrary für mehrere Projekte.

Vergeben Sie Namen und Notiz und nehmen Sie das Projekt auf. Suchen Sie nach Titel, Notiz oder ursprünglichem Dateinamen und öffnen Sie einen Treffer per Doppelklick. Mit **Aktualisieren** ersetzen Sie den markierten Eintrag. Eine separate Datei aktualisiert die Ablage nicht. **Kopieren** sichert die gesamte Ablage und hält die Verbindung zum Original. Trennen Sie die Verbindung vor dem Verschieben. Schützen Sie die unverschlüsselte SQLite-Datei wie die Originalbilder.

Gelöschte Projekte landen im **Papierkorb** der Bibliothek. Markieren Sie dort den Eintrag und wählen Sie **Als Kopie wiederherstellen**. Die Kopie erhält eine neue ID.

<a name="assistant"></a>

## Modell und Datenfreigabe im Assistenten

Öffnen Sie **Assistent → Modell**. Prüfen Sie Anbieter, API-URL und Modell-ID, tragen Sie Ihren Schlüssel ein und wählen Sie **Speichern und zurück**. Dies sendet noch keine Anfrage. Kontrollieren Sie nach einem Neustart die verdeckte Schlüsselanzeige. Windows schützt die Einstellungen je Benutzer über DPAPI.

Bei DeepSeek beträgt das voreingestellte Budget 1.048.576 Token einschließlich der Antwort. Tragen Sie bei Bedarf etwa 32768 ein. **Max** stellt den Standard wieder her. Fragen Sie zunächst mit Ctrl+Enter nach der Punktzahl. Prüfen Sie jede vorgeschlagene Aktion vor der Freigabe. **Stopp** verhindert weitere Schritte, bereits ausgeführte Änderungen bleiben erhalten.

Anfragen können Nachrichten, Arbeitszustand, Bedienelemente und Ergebnisse übertragen. Nutzen Sie für vertrauliche Daten einen vertrauenswürdigen lokalen Dienst. Schreiben Sie keine Schlüssel in Anfragen oder Projektdateien.

<a name="automation"></a>

## WorkBuddy, Codex und PowerShell anbinden

Starten Sie PlotPicker unter demselben Windows-Konto. Prüfen Sie unter **Assistent → MCP / CLI** die Bereitschaft und die Prozessnummer PID. Kopieren Sie die WorkBuddy-Konfiguration. Fügen Sie das JSON in eine leere MCP-Konfiguration ein oder ergänzen Sie den Eintrag plotpicker unter mcpServers. Für Codex übernehmen Sie die eigene Konfiguration in config.toml. Erzeugen Sie sie nach einem Umzug neu.

Prüfen Sie zunächst mit plotpicker_sessions und plotpicker_state nur lesend die Punktzahl und den Status. Wählen Sie bei mehreren Fenstern die richtige PID. In PowerShell im Installationsordner helfen folgende Befehle

~~~powershell
.\plotpicker.cmd ui sessions
.\plotpicker.cmd ui audit
.\plotpicker.cmd ui state
.\plotpicker.cmd ui describe
.\plotpicker.cmd mcp-config
~~~

Prüfen Sie Änderungen nach Abschluss des Hintergrundvorgangs erneut. Externe Programme können ungespeicherte Arbeit sehen und Daten weiterleiten. Setzen Sie vor dem Start PLOTPICKER_AUTOMATION=0, um die externe Steuerung zu deaktivieren.

<a name="whole"></a>

## Gesamtbild und beide Y-Achsen prüfen

Importieren Sie ein Bild oder fügen Sie es ein und drücken Sie **Ctrl+Shift+A**. PlotPicker sucht Rahmen, Achsen, Legenden und Messzeichen. Blättern Sie im Entwurf durch alle Seiten. Kontrollieren Sie bei jeder Y-Achse die Seite, die zugehörige Reihe und die Einheit.

Drei Teilbilder können fünf Auswertungsseiten ergeben, wenn zwei davon eine zusätzliche rechte Achse haben. Im Beispiel mit Datumsachse zeigt das zweite Teilbild links die Fugenbewegung in mm und rechts die tägliche Lufttemperatur in °C.

Sichern Sie die Gruppe vor der Bestätigung mit Ctrl+S als Entwurf. Prüfen Sie auch Seiten ohne Werte. Bestätigen Sie anschließend alle Seiten und speichern Sie erneut als Projekt.

<a name="readings"></a>

## Datumswerte, Spannungsskalen und verdeckte Symbole

Öffnen Sie nach der Gesamtprüfung mit **Ctrl+Shift+J** die Sonderprüfung. Bei einer Datumsachse können Sie Einzelwerte je Datum, einen repräsentativen Wert je Reihe und gerundetem Tag oder die Knoten der gezeichneten Linie prüfen. Vergleichen Sie vor der Übernahme eines Tageswertes Minimum und Maximum. Unklare Datumsangaben können leer bleiben. Trennen Sie die Werte unterschiedlicher Achsen.

Fehlt die Radialskala, prüfen Sie Vergleichsdiagramm, Einheit und Versuchszustand oder geben Sie einen bekannten Radius ungleich null an. Fehlt ein Bezug, behalten Sie Pixelwerte bei. Unterscheiden Sie eine aus sichtbaren Symbolrändern rekonstruierte Lage von einer Schätzung aus benachbarten Richtungen und dokumentieren Sie den Bezugsbereich.

<a name="first"></a>

## Erster Messpunkt mit 05a

Speichern Sie offene Arbeiten und wählen Sie **Hilfe → Beispiele → 05a**. Ziehen Sie im linken oberen Teilbild mit **Rahmen** vom oberen Ende der linken Achse zum rechten Ende der unteren Achse. Folgen Sie dem schwarzen Rahmen und lassen Sie die Beschriftung außen.

Unter **Achsen** belassen Sie die Pixelwerte. Wählen Sie beide Skalen linear. X entspricht εₐ von links 0 bis rechts 12 %, Y dem Deviator q von unten 0 bis oben 150 kPa. Wählen Sie **Manuell**. Die Bildmitte sollte etwa (6, 75) anzeigen.

Wählen Sie die VC-Testreihe und klicken Sie in den offenen roten Kreis knapp rechts von X = 6. Erwarten Sie etwa **6,2 % und 135 kPa**. Bei 132 kPa haben Sie vermutlich die Prognose getroffen. Wiederholen Sie den Schritt nach Ctrl+Z. Speichern Sie mit Ctrl+S und exportieren Sie mit Ctrl+E. Prüfen Sie in **读数 1** die Zellen A3 und B3.

<a name="journey"></a>

## Kurvenäste verfolgen und Lücken erkennen

Drücken Sie **Ctrl+Shift+R**, wählen Sie eine Zeile und dann **Gesamt**. Verfolgen Sie den Strich vor und hinter der Kreuzung. Klicken Sie für die Fortsetzung auf einen eindeutig getrennten Abschnitt. Die orange Vorschau ändert Ihre Daten erst nach **Übernehmen**. Prüfen Sie Anfang und Ende des geänderten Bereichs.

Wenn Linien zusammenlaufen, können Sie einen belegten gemeinsamen Abschnitt beibehalten. Lassen Sie eine Lücke, wenn sich der weitere Verlauf nicht sicher bestimmen lässt. **Ctrl+Shift+U** öffnet eine verkürzte Prüfung für Entlastungsäste und für Kurvenanfänge, die eine Achse verdeckt. Kontrollieren Sie die Lage des letzten erkennbaren Punktes im vergrößerten Bild.

<a name="vision"></a>

## Optionale Bildhilfe und lokale Modelle

Bestätigen Sie die Kalibrierung und öffnen Sie mit **Ctrl+Shift+I** die Bildhilfe. Prüfen Sie unter **Ausschnitt** und **Text**, welche Bildteile und Begleitinformationen Sie freigeben möchten. Starten Sie für eine lokale Auswertung zuerst einen kompatiblen Bilddienst und prüfen Sie Port und Modell. Wählen Sie **Lokal prüfen**.

Vergleichen Sie vorgeschlagene Einheiten und Bildunterschriften mit der Vorlage. Prüfen Sie bei jedem Symbol, ob es eine Messung oder eine Prognose darstellt. Folgen Sie Hinweispfeilen bis zur Spitze. Wählen Sie je Vorschlag **Annehmen**, **Ablehnen** oder **Offen**. Übertragen Sie geprüfte Einträge mit **Zur Legende** und bestätigen Sie die Zuordnung erst nach erneutem Vergleich.

<a name="literature"></a>

## Schnellauswahl und einzelne PDF-Seiten

Drücken Sie bei geöffnetem Bild **Ctrl+Q** oder fügen Sie ein Bild mit **Ctrl+Shift+V** direkt zur Schnellauswahl ein. Klicken Sie auf den gewünschten Strich. Prüfen Sie die Abschnittsgrenzen, bevor Sie Zwischenwerte berechnen. Kopieren Sie bei Bedarf die Werte samt Quelle, um Messzeichen, abgetastete Verläufe und interpolierte Stellen auseinanderzuhalten.

Für mehrseitige Dokumente öffnen Sie mit **Ctrl+B** den PDF-Bereich. Wählen Sie Datei und Zielordner, geben Sie Seiten an und suchen Sie Diagrammrahmen. Ergänzen Sie fehlende Rahmen von Hand. Verknüpfen Sie eine Quelltabelle nur bei passender Reihe und Einheit. Markieren Sie die gewünschten Rahmen, wählen Sie **Ausführen** und öffnen Sie anschließend den Entwurf. Mit **Wiederholen** bearbeiten Sie einen fehlerhaften Eintrag einzeln.

<a name="files"></a>

## Bilder importieren und Projekte wechseln

Verwenden Sie Ctrl+I für Dateien und Ctrl+V für die Zwischenablage. Klicken Sie vor dem Einfügen außerhalb von Textfeldern. Erfassen Sie bei Bildschirmfotos auch Achsentitel, Skalen und Legende. Transparente Flächen erscheinen weiß. Bei mehreren Einzelbildern wird das erste gelesen. HEIC und HEIF benötigen passende Windows-Codecs.

Mit **Ctrl+Alt+I** importieren Sie ein einseitiges PDF, SVG oder WMF direkt. Vergrößern Sie das Bild und unterscheiden Sie gemessene Symbole von Knoten der Vektorlinie. Nach Auswahl eines Beispiels in der Liste müssen Sie es noch laden.

Ctrl+O öffnet das gespeicherte Projekt mit Bild und Kalibrierung, selbst wenn die Quelle verschoben wurde. Ctrl+W schließt das Projekt, Alt+F4 beendet PlotPicker. **Abbrechen** lässt das Projekt geöffnet.

<a name="axes"></a>

## Achsen automatisch lesen oder manuell kalibrieren

Klicken Sie auf **Achsen lesen** und wählen Sie das Teilbild. Prüfen Sie alle vier Ränder, die Einheiten, Minuszeichen, Dezimalstellen und den Skalentyp. Der blaue Rahmen zeigt die aktuelle Skalenmarke. Ein ! kennzeichnet ausgeschlossene, ein * bearbeitete Marken. Ein großer Pixelfehler bei ausgelassener Marke bedeutet, dass die übrigen Marken eine andere Lage erwarten lassen.

Korrigieren Sie den Wert und drücken Sie Enter oder **Neu rechnen**. Entfernen Sie irrtümlich erkannte Beschriftungen. Wählen Sie zur manuellen Kalibrierung je Achse zwei bekannte, weit auseinanderliegende Marken. Prüfen Sie die Anzeige an einer dritten Marke. Beim Wechsel von MPa zu kPa müssen Sie beide Referenzwerte mit 1000 multiplizieren. Der Einheitentext allein rechnet keine Werte um.

<a name="scales"></a>

## Fünf Übungsbilder zur Kalibrierung

Wählen Sie eine Skala, speichern Sie die PNG-Datei und importieren Sie sie. Schalten Sie mit A den Fang aus. Ziehen Sie einen Rahmen um das Rechteck und geben Sie auch bei logarithmischen Achsen die aufgedruckten Werte direkt ein. Lesen Sie X von links nach rechts und Y von unten nach oben.

**Linear** mit X von 0 bis 20 und Y von 0 bis 100 ergibt im mittleren Kreis (10, 50). Bei **logarithmischem X** von 1 bis 10000 ergibt sich (100, 50). Bei linearem X und **logarithmischem Y** von 0,01 bis 100 ergibt sich (10, 1). Bei **zwei logarithmischen Achsen** ergibt sich (100, 1).

**Umgekehrte Achsen** mit X von 20 bis 0 und Y von 60 bis −20 ergeben (10, 20). Stimmen nur die Enden, prüfen Sie den Skalentyp. Logarithmen erfordern positive Werte.

<a name="special"></a>

## Innenliegende Achsen und mehrere Rahmen

Suchen Sie in **Gesamt** den zugehörigen Rahmen und wechseln Sie zur Kontrolle auf **Teilbild**. Wenn die Achsen einander im Inneren schneiden, bestimmen Sie zunächst das äußere Rechteck des Datenbereichs. Verwenden Sie eindeutig beschriftete Marken als Referenzen. Auch Marken im Inneren eignen sich, wenn ein Endwert fehlt.

Achten Sie bei Tiefenachsen auf die Vorzeichen und prüfen Sie bei oben beschrifteten Achsen die Leserichtung. Übertragen Sie die Skala des Hauptbildes nur dann auf einen Ausschnitt, wenn die Zuordnung überprüfbar ist. Testen Sie jedes Teilbild an einer weiteren bekannten Stelle. Speichern Sie ein Projekt mit mehreren Teilbildern, bevor Sie einen Einzelentwurf beginnen.

<a name="legend"></a>

## Legende, Fälle und Reihen zuordnen

Klicken Sie auf **Weiter zur Legende**. Wählen Sie einen Eintrag und suchen Sie das zugehörige Messzeichen oder die Spitze der Hinweislinie. Prüfen Sie Farbe, Stil, Rolle und Fall. Übernehmen Sie Änderungen mit **Bearbeiten**. Entfernen Sie Fehlzuordnungen mit **Ausschließen**. Mindestens ein Eintrag muss erhalten bleiben.

Geben Sie den VC-Messpunkten und der VC-Prognose eindeutige Namen, denselben Fall VC und die Rollen **Test** und **Prognose**. Bestätigen Sie die Zuordnung und übernehmen Sie die Reihen. Gibt es schon Punkte, korrigieren Sie einzelne Einträge unter **Reihen**. Verwenden Sie **Reihen halten**, wenn die vorbereiteten Reihen eines Beispiels bereits stimmen.

<a name="pick"></a>

## Punkte setzen, ergänzen, ordnen und löschen

Blenden Sie die Überlagerung ein und entsperren Sie die aktive Reihe. Klicken Sie unter **Daten** auf die Zeichenfläche. P setzt Punkte, I fügt einen fehlenden Punkt ein, S wählt vorhandene Punkte aus. Zoomen Sie mit dem Mausrad und verschieben Sie die Ansicht mit der rechten oder mittleren Maustaste. Fixieren Sie die Lupe mit Tab, doppelklicken Sie darin und lösen Sie sie mit Tab.

Pfeiltasten verschieben um 1 Pixel, mit Shift um 0,1 Pixel. **XY setzen** übernimmt genaue Koordinaten. Wählen Sie am ersten Punkt eines neuen Abschnitts **Teilen**, zum Verbinden **Vereinen**.

Ziehen Sie mit R über die Punkte in Kurvenrichtung und prüfen Sie die blauen Nummern. E zeigt zu löschende Punkte rot. Vertikales Ziehen mit Shift ändert die Pinselgröße. Esc bricht vor dem Loslassen ab, Ctrl+Z danach. V wechselt die Ansicht.

Nach Bestätigung kopiert Ctrl+C oder Ctrl+Insert die ursprünglichen X/Y-Werte mit Abschnittslücken. Ctrl+Shift+C ergänzt Details, Ctrl+Alt+C erfasst alle belegten Reihen des Teilbilds einschließlich ausgeblendeter Reihen.

<a name="auto"></a>

## C14 erkennen und den Entwurf bestätigen

Laden Sie **C14**, klicken Sie auf **Achsen lesen** und prüfen Sie X von 0 bis 20 % und Y von 0 bis 14000 kPa. Behalten Sie mit **Reihen halten** die Vorgaben des Beispiels. Prüfen Sie unter **Auto** alle acht Stile der vier Fälle. Wählen Sie die aktuelle Reihe oder alle sichtbaren, entsperrten Reihen. Ein gewöhnlicher Durchlauf erfasst bis zu zwölf Reihen.

Wird ein Legendensymbol als Datenpunkt erkannt, rahmen Sie es mit **Ausschließen** knapp ein. Starten Sie die Erkennung und prüfen Sie orange Markierungen über **Nächster Fall**. Kontrollieren Sie auch unmarkierte Extremwerte und Endpunkte. Korrigieren Sie den Verlauf, lesen Sie eventuelle Hinweise zum Ersetzen vorhandener Werte und wählen Sie **Bestätigen**.

<a name="repair"></a>

## Kreuzungen und unterbrochene Linien korrigieren

Gehen Sie unter **Prüfen** gruppenweise durch die auffälligen Punkte. **Geprüft** dokumentiert die Prüfung und bewahrt den ursprünglichen Hinweis. Die Koordinaten bleiben dabei unverändert. Verschieben Sie einzelne fehlerhafte Punkte unter **Daten**.

Für einen längeren Fehler wählen Sie eine sichtbare, entsperrte Linie und **Neu folgen**. Beginnen und enden Sie an zwei korrekten Originalknoten im selben durchgehenden Abschnitt. Setzen Sie vor dem Endpunkt mit Shift und Klick bis zu 32 Leitpunkte. Falls zwei Kurven nach einer Kreuzung vertauscht sind, wählen Sie eine zweite bearbeitbare Kurve derselben Rolle. Verwenden Sie **Tauschen** am tatsächlichen Schnittpunkt. Prüfen Sie beide hervorgehobenen Fortsetzungen, bevor Sie die Vorschau übernehmen.

<a name="sample"></a>

## Prognoselinien neu abtasten

Öffnen Sie nach der Bestätigung **Abtasten**. Wählen Sie eine sichtbare, entsperrte Prognoselinie mit mindestens zwei Knoten. Geben Sie die Punktzahl oder den Abstand vor. Bei einem monotonen Abschnitt von X = 0 bis 20 ergeben fünf Punkte die Werte 0, 5, 10, 15 und 20. Bei 101 Punkten beträgt der Abstand 0,2, bei Prozentachsen also 0,2 Prozentpunkte.

Für steile Kurven wählen Sie Y, für Schleifen oder sehr unterschiedliche Einheiten die Bogenlänge in Bildpixeln. Prüfen Sie die **Vorschau**. Steigt die Abweichung vom erfassten Verlauf über einen Pixel, erhöhen Sie die Punktzahl oder verringern den Abstand. Abschnittsenden bleiben erhalten, Lücken bleiben offen. **Anwenden** übernimmt die Abtastung für die Ausgabe, **Knoten zurück** stellt die ursprünglichen Knoten wieder her. Messpunkte bleiben unverändert.

<a name="compare"></a>

## Messung und Prognose vergleichen

Ordnen Sie beiden Reihen denselben Fall zu. Halten Sie unter **Vergleich** X fest, um Y zu vergleichen, oder Y, um X zu vergleichen. Wählen Sie eine Beobachtung und kontrollieren Sie den Schnitt mit der Prognoselinie. Die **Differenz** entspricht immer der Prognose abzüglich des Messwertes. Der Vergleich verwendet unabhängig von der Ausgabeabtastung die ursprünglichen Knoten.

Prüfen Sie bei Schleifen die violetten Kandidaten in Verlaufsrichtung. Bestätigen Sie mit **Ast wählen** den richtigen Ast. Dies gilt für die aktuelle Zeile und Vergleichsrichtung. **Lösen** stellt die automatische Auswahl wieder her. Lassen Sie Lücken, Werte außerhalb des Bereichs und zweifelhafte Zuordnungen offen. Prüfen Sie den Vergleich nach Änderungen der Kalibrierung oder Geometrie erneut.

<a name="multi"></a>

## Zwei Teilbilder gemeinsam auswerten

Erstellen Sie unter **Teilbild** aus Rahmen einzelne Teilbilder oder führen Sie Einzelprojekte zusammen. Versuchen Sie 05a und 05b mit gemeinsamer X-Achse. Ordnen Sie unter **Abgleich** die Fälle zu, prüfen Sie die Einheiten und bestimmen Sie die Bilder A und B. Wählen Sie einen Knoten auf A. Kontrollieren Sie den zugeordneten Punkt auf B, insbesondere weitere Schnittpunkte und Lücken nahe einem Richtungswechsel.

Speichern Sie die gesamte Gruppe. Ctrl+Shift+E exportiert das gewählte Paar. Prüfen Sie unsichere Stellen auf der Offline-Prüfseite. Aus **三列配读** können Sie etwa εₐ, q und p′ kopieren. **双图配读** dokumentiert die Zuordnung. Entscheidend sind gemeinsame Größe und Ast. Gleiche Zeilennummern reichen nicht aus. Wiederholen Sie den Abgleich nach Korrekturen.

<a name="pair"></a>

## Zwei Diagramme bei gleichem q verbinden

Für diesen Spezialfall benötigen Sie zwei bestätigte Projekte mit linearen Achsen, identischen Ausgangspixeln und q in **MPa**. Das Beispiel 05a verwendet kPa.

Erstellen Sie zuerst aus dem vollständigen Bild B mit p′ in MPa oder der dimensionslosen Porenzahl e auf der horizontalen Achse und q auf der vertikalen Achse. Bestätigen Sie die Versuchspfade. Ein Pfad braucht mindestens zwei Knoten. Speichern Sie B.plotpicker. Importieren Sie dasselbe Bild erneut für A mit εₐ in % und q in MPa. Prüfen Sie Anfangsdruck oder Porenzahl und speichern Sie A.plotpicker.

Drücken Sie in A **Ctrl+Shift+E**, wählen Sie B und eine neue Arbeitsmappe. Prüfen Sie auf **按 q 配读** die A-Knoten und benachbarten B-Knoten. Bewahren Sie die Reihenfolge der Be-, Ent- und Wiederbelastung. Vergleichen Sie an Extrema die Zuordnung bei exakt gleichem q mit möglichen Schätzungen.

<a name="cu-density"></a>

## Gleichfarbige CU-Kurven trennen und abtasten

Bereiten Sie für CU-Versuche an Toyoura-Sand die Projekte A und B wie beim Abgleich über q vor. Kontrollieren Sie die Pfeilspitzen. Verfolgen Sie steigende und fallende Äste sowie die Wiederbelastung getrennt. Prüfen Sie im Blatt **CU自适应取样** zuerst unsichere Stellen. Standardmäßig werden höchstens 49 zuordenbare Originalknoten je Fall ausgewählt. Vergleichen Sie die Werte anhand der A-Knotennummer mit der vollständigen Tabelle.

Mit --cu-points setzen Sie für den Scan oder Paarexport eine Grenze von 2 bis 100000. --cu-uniform wählt nahe Knoten in gleichen Bogenabständen auf A. Prüfen Sie bei gleichem Budget die Abweichung beider Kurven, Extrema und kurze Abschnitte. Die Auswahl ändert nur die Zusatztabelle.

~~~powershell
.\plotpicker.cmd export ".\A.plotpicker" --with-b ".\B.plotpicker" --cu-points 80 -o ".\CU80.xlsx"
~~~

<a name="cu-active"></a>

## Entscheidungen und fehlende Rückwege dokumentieren

Öffnen Sie im nummerierten Scanordner **主动复核.html**. Prüfen Sie Fragennummer und Druck. Blenden Sie die blaue Linie aus, vergrößern Sie die Details zwei- oder vierfach und vergleichen Sie beide Wege vor und hinter der Kreuzung bis zum Ende. Die Zahl abweichender Knoten beschreibt den Umfang der Änderung.

Exportieren Sie die Antworten und übergeben Sie sie für dasselbe unveränderte Original mit --cu-answers. Nutzen Sie --cu-library für bestätigte frühere Entscheidungen. Kontrollieren Sie Vorschläge für jedes neue Bild. Kombinieren Sie --cu-answers weder mit --cu-feedback noch mit --cu-local oder --picks.

Fehlt der Rückweg, vergleichen Sie mögliche Verläufe getrennt mit der Referenz bei konstantem Druck. Lassen Sie p′ in der Haupttabelle leer, wenn keine eindeutige Zuordnung gelingt.

<a name="cu-feedback"></a>

## Alternative Pfade, Extrempunkte und Neuberechnung

Öffnen Sie **候选复核.html** im Scanordner. Wählen Sie Fall und Abschnitt und navigieren Sie mit den Pfeiltasten. Halten Sie die Leertaste gedrückt, um Markierungen auszublenden. Prüfen Sie links die Herkunft der Linie und rechts die Originalpixel. Übergeben Sie exportierte Entscheidungen mit --cu-feedback.

Legen Sie in **折返复核.html** den Umkehrpfad für --cu-route fest. Kontrollieren Sie beide Äste und erfassen Sie in **峰谷复核.html** die Anker für --cu-pins. Rechnen Sie in einem neuen Ordner erneut.

~~~powershell
.\plotpicker.cmd scan ".\CU.png" --cu-route ".\route.json" --cu-pins ".\pins.json" -o ".\CU2"
~~~

Vergleichen Sie auch benachbarte Äste der alten und neuen Überlagerung. Bewahren Sie die früheren JSON-Dateien auf. Nutzen Sie --cu-library für Hinweise aus anderen Bildern und prüfen Sie jede Übertragung.

<a name="export"></a>

## Excel, TXT und DAT exportieren

Schließen Sie Vorschauen, bestätigen Sie den Entwurf mit mindestens einem Punkt und speichern Sie das Projekt. Der Export enthält auch gesperrte und ausgeblendete Reihen mit Daten. Bei Prognosen gilt die angewandte Abtastung.

**Ctrl+E** erstellt eine XLSX-Datei auch ohne installiertes Excel. Im Blatt **读数 1** belegt jede Reihe ab Zeile 3 ein X/Y-Paar. Bei C14 finden Sie für Fall 800 die Messung in A/B und die Prognose in C/D. E bleibt frei. Der nächste Fall beginnt bei F. Ändern Sie Werte im Datenblatt und erhalten Sie die Formeln in **重绘数据**. Prüfen Sie vor dem Teilen das eingebettete Originalbild.

Optional ergänzen Sie unter **Einstellungen** die Pixelkoordinaten u nach rechts und v nach unten, die Erfassungsmethode und Prüfhinweise.

**Datei → TXT-Export** erzeugt tabgetrennten UTF-8-Text mit BOM und Überschriften. Importieren Sie Namen als Text. **DAT-Export** schreibt UTF-8 ohne BOM mit X und Y je Zeile. Überspringen Sie Kommentarzeilen mit #. Leerzeilen trennen Abschnitte. 12 % erscheint als 12.

<a name="batch"></a>

## Stapelverarbeitung mit PowerShell

Öffnen Sie PowerShell im Ordner von plotpicker.cmd. Erzeugen Sie ein neues Ziel und verarbeiten Sie das mitgelieferte Gesamtbild einschließlich aller Teilbilder.

~~~powershell
$out = Join-Path $env:TEMP ("PlotPicker-" + [guid]::NewGuid())
.\plotpicker.cmd documents ".\resources\05_VC_HC_试验与预测.png" -o $out
Get-ChildItem -LiteralPath $out
~~~

Erwarten Sie eine XLSX-Datei, einen bearbeitbaren Entwurf und eine JSON-Liste. Ein früherer Test mit Version 0.3.0 ergab 1629 Kandidaten auf drei Datenblättern.

**whole** fasst die Seiten je Bild in einem Entwurf zusammen. **scan** erstellt index.json und nummerierte Unterordner mit overlay.svg und draft.json zur Analyse. Öffnen Sie im Arbeitsbereich die .plotdraft-Datei. Mit **export** verarbeiten Sie ein gespeichertes Projekt.

~~~powershell
.\plotpicker.cmd export ".\practice.plotpicker" -o ".\result.xlsx"
.\plotpicker.cmd scan --help
~~~

Die Ordnersuche erfasst die erste Ebene. Eine Wiederholung mit einer Picks-Datei bis 256 KiB erfordert das unveränderte Einzelbild. Prüfen Sie bei abweichendem Fingerabdruck Zuschnitt oder erneute Komprimierung.

<a name="keys"></a>

## Tastenkürzel und Aktivierung

**Alt+F**, **Alt+E**, **Alt+V** und **Alt+H** öffnen Datei, Bearbeiten, Ansicht und Hilfe. Ctrl+I importiert, Ctrl+O öffnet, Ctrl+S speichert. Ctrl+Z macht Änderungen rückgängig, Ctrl+Y stellt sie wieder her, Esc beendet eine Vorschau. Ctrl+Shift+A prüft das Gesamtbild, Ctrl+Shift+R einen Verlauf. Ctrl+E exportiert die Daten, Ctrl+Shift+E ein Paar. Öffnen Sie mit F1 das Handbuch und verwenden Sie Ctrl+F zum Suchen oder Ctrl+P zum Drucken.

Die Titelleiste zeigt die verbleibenden Tage des 30-tägigen Testzeitraums oder die Aktivierung an. Kopieren Sie unter **Hilfe → Registrierung und Lizenz** den Maschinencode, folgen Sie den Hinweisen und prüfen Sie den Aktivierungscode. Nach Ablauf können Sie weiter ansehen und speichern. Punktaufnahme, Entwürfe, Bestätigung, Export und CLI-Verarbeitung benötigen eine gültige Lizenz.

<a name="updates"></a>

## Installation und Updates unter Windows x64

Wählen Sie auf der GitHub-Veröffentlichungsseite unter „Assets“ die einzelne EXE oder das vollständige ZIP. Prüfen Sie den SHA-256-Wert der jeweiligen Datei. Bei Abweichungen laden Sie sie erneut herunter. Entpacken Sie das ZIP vollständig. Die automatisch erzeugten Quellarchive enthalten nur öffentliche Dokumentation. Speichern Sie Ihre Arbeit und schließen Sie PlotPicker vor der Installation. Behalten Sie bei einem Update den Installationsordner bei.

Etwa vier Sekunden nach dem Start sucht die installierte Anwendung nach Updates. Unter **Hilfe → Über PlotPicker** können Sie die Suche selbst starten. Prüfen Sie Version und Größe, bevor Sie den Download bestätigen. Die Anwendung prüft das signierte Verzeichnis und die Prüfsumme des Installationsprogramms. Bestätigen Sie die Installation separat oder arbeiten Sie weiter. Prüfen Sie nach dem Neustart die Version.

<a name="faq"></a>

## Fehler finden und Ergebnisse kontrollieren

**Ein Klick setzt keinen Punkt.** Wechseln Sie zu **Daten**, bestätigen Sie die Kalibrierung, zeigen Sie die Überlagerung an und entsperren Sie die aktive Reihe. Drücken Sie auf der Zeichenfläche P.

**Der Export bleibt grau.** Übernehmen Sie Eingaben, schließen Sie Vorschauen und prüfen Sie, ob mindestens ein Punkt vorhanden ist. Warten Sie das Ende der Erkennung ab und bestätigen Sie den Entwurf.

**Die Datei öffnet sich nicht.** Folgen Sie dem angezeigten Pfad und wählen Sie für .xlsx über „Öffnen mit“ Excel oder WPS. Schließen Sie eine geöffnete Zieldatei oder wählen Sie einen anderen Namen.

**Die Punktzahl weicht ab.** Prüfen Sie Teilbild, Achsenseite, Abtastung und Abschnittsgrenzen. Vergleichen Sie Anfang, Ende und Extrema jeder Reihe mit der Vorlage. Bewahren Sie das Projekt zusammen mit dem Export auf.
