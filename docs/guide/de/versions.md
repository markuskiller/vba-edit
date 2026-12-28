# Umstieg von 0.5.1 auf 0.6.1

~~~{raw} html
<p>Diese Dokumentation beschreibt vba-edit<!-- edition -->. Die Befehle und Optionen aus 0.5.1 sind in allen vier Office-Anwendungen weiterhin verfügbar. Derselbe Befehl kann jetzt andere Dateien auswählen, andere Änderungen speichern oder einen anderen Exitcode liefern. Wenn du schon 0.6.0 verwendest, achte auf die Zeilen mit <strong>0.6.1</strong>. Diese Bezeichnung fasst die Änderungen aller Vorabversionen von 0.6.1 zusammen. In einer frühen Vorabversion können einzelne Korrekturen noch fehlen.</p>
~~~

~~~{raw} html
<p>Ab 0.6.1a2 verwendet der <a href="config-gen.html">Config Generator</a> die Kontrollkästchen von Tkinter mit einem dunklen Design. Bestehende TOML-Dateien funktionieren wie bisher. Bei einer Neuinstallation werden Pillow und ttkbootstrap nicht mehr mitinstalliert.</p>
~~~

~~~{raw} html
<p>Ab 0.6.1a3 verwendet der Windows-Build festgelegte Versionen der Python-Pakete. Die automatischen Prüfungen stellen sicher, dass die Paketdateien mindestens sieben Tage alt sind, und prüfen die installierten Pakete auf bekannte Sicherheitslücken. Wenn du pip oder uvx verwendest, wählt das jeweilige Werkzeug weiterhin kompatible Versionen aus. Beim Umstieg von 0.6.1a2 musst du deine Konfiguration nicht ändern.</p>
~~~

(after-a4)=
## Vor der Prüfung mit check

~~~{raw} html
<div class="callout warn">
  <p><strong>Verwendest du 0.5.1 bis und mit 0.6.0a4?</strong> Speichere deine Arbeit, schliesse die Office-Anwendung und führe <code data-fixed="">check</code> in einem leeren Ordner aus. Schliesse vor <code data-fixed="">check all</code> alle vier Anwendungen. Diese Versionen können <code data-fixed="">test.xlsm</code>, <code data-fixed="">test.docm</code>, <code data-fixed="">test.pptm</code> oder <code data-fixed="">test.accdb</code> im aktuellen Ordner überschreiben oder löschen und eine bereits geöffnete Anwendung beenden.</p>
</div>
~~~

~~~{raw} html
<p>Ab 0.6.0rc1 verwendet <a href="check.html">check</a> einen eigenen temporären Ordner und lässt bereits geöffnete Anwendungen offen. Ist in Access eine Datenbank geöffnet, prüft der Befehl deren VBA-Projekt.</p>
~~~

~~~{raw} html
<p><strong>Vor dem ersten Export nach dem Umstieg</strong> sichere das Dokument und den Quellordner. Exportiere in einen neuen Ordner und vergleiche ihn vor dem Import mit deiner Arbeitskopie. Prüfe besonders die Speicherorte, Umlaute und das Layout der UserForms.</p>
~~~

(upgrade-config)=
## Installation und Konfiguration

~~~{raw} html
<div class="table-wrap"><table>
  <thead><tr><th scope="col">Bereich und Version</th><th scope="col">Was sich für dich ändert</th></tr></thead>
  <tbody>
    <tr><td><strong>Python 3.10</strong><br>0.6.0</td><td>Version 0.5.1 lief noch mit Python 3.10. Für pip oder uvx brauchst du jetzt mindestens Python 3.11. Für die <a href="install.html">Windows-Programme</a> brauchst du keine separate Python-Installation.</td></tr>
    <tr><td><strong>Relative Pfade</strong><br>0.6.0</td><td>Bei <code data-fixed="">file = "Book.xlsm"</code> und einer Konfigurationsdatei im Ordner <code data-fixed="">conf</code> verwies <code data-fixed="">{file.path}/src</code> früher auf <code data-fixed="">conf/src</code>, auch wenn die Arbeitsmappe im aktuellen Ordner lag. Jetzt verweist der Platzhalter auf <code data-fixed="">src</code> neben der Arbeitsmappe. Mit <code data-fixed="">{config.path}/src</code> behältst du den bisherigen Speicherort. <a href="config.html#placeholders">Pfadbeispiele</a></td></tr>
    <tr><td><strong>Excel mit xlwings</strong><br>0.6.1</td><td>Ein relativer Pfad bei <code data-fixed="">-f</code> beginnt jetzt im Arbeitsordner. Früher suchte xlwings im Ordner aus <code data-fixed="">--vba-directory</code>. Gib bei gleichnamigen Dateien den absoluten Pfad zur Arbeitsmappe an.</td></tr>
    <tr><td><strong>Unlesbare Konfiguration</strong><br>0.6.0</td><td>Fehlte die Datei aus <code data-fixed="">--conf</code> oder war ihr TOML ungültig, konnte der Befehl mit den Standardwerten am aktiven Dokument weiterarbeiten. Jetzt bricht er ab. Korrigiere die Datei vor dem nächsten Versuch.</td></tr>
    <tr><td><strong>Bestehende TOML-Dateien</strong><br>0.6.1</td><td>Leere Dateien, Schlüssel ausserhalb einer Tabelle, unbekannte Schlüssel oder Tabellen und falsche Werttypen führen zum Abbruch, bevor vba-edit ein Dokument öffnet. Verschiebe Einstellungen aus bisher ignorierten Tabellen wie <code data-fixed="">[excel]</code> nach <code data-fixed="">[general]</code> oder <code data-fixed="">[references]</code>. Schreibe <code data-fixed="">false</code> ohne Anführungszeichen. Der <a href="config-gen.html">Konfigurationsgenerator</a> prüft die Datei beim Öffnen und Speichern.</td></tr>
    <tr><td><strong>Gemeinsame Einstellungen</strong><br>0.6.1</td><td>Einstellungen unter <code data-fixed="">[references]</code> können einen Quellcodeexport nicht mehr auf ein anderes Dokument umlenken. Gib das Dokument unter <code data-fixed="">[general]</code> an. Ein dort gesetztes <code data-fixed="">force_overwrite</code> gilt nicht mehr für den Verweisabgleich. Prüfe auch <code data-fixed="">refs_file</code>. vba-edit ersetzt jetzt den Platzhalter in <code data-fixed="">{file.name}_refs.toml</code>.</td></tr>
  </tbody>
</table></div>
~~~

(upgrade-documents)=
## Geöffnete Dokumente und Cloud-Dateien

~~~{raw} html
<div class="table-wrap"><table>
  <thead><tr><th scope="col">Bereich und Version</th><th scope="col">Was sich für dich ändert</th></tr></thead>
  <tbody>
    <tr><td><strong>Wer schliesst das Dokument?</strong><br>0.6.0</td><td>In 0.5.1 konnten <code data-fixed="">export</code> und <code data-fixed="">references -f</code> dein geöffnetes Dokument schliessen und ungespeicherte Änderungen verwerfen. Speichere in alten Versionen zuerst. Heute musst du das Dokument selbst schliessen, wenn der nächste Schritt eine entsperrte Datei braucht. PowerPoint schliesst eine von <code data-fixed="">export</code> geöffnete Präsentation jetzt, ausser du gibst <code data-fixed="">--keep-open</code> an. <a href="document.html">Dokumentwahl</a></td></tr>
    <tr><td><strong>OneDrive und SharePoint</strong><br>0.6.1</td><td>Meldet Office eine URL, kann der nächste Befehl die geöffnete Datei wiederverwenden, wenn sich ihr lokaler Pfad bestätigen lässt. Andernfalls speichere und schliesse sie und gib den lokalen synchronisierten Pfad mit <code data-fixed="">--file</code> an. Wähle im Explorer für den VBA-Ordner <strong>Immer auf diesem Gerät behalten</strong>. Verweise kannst du im aktiven Dokument weiterhin verwalten. Gib für deren Export oder Import bei unbekanntem lokalem Pfad <code data-fixed="">-r</code> an.</td></tr>
    <tr><td><strong>Access-Datenbanken</strong><br>0.6.0</td><td>Meldet Access mehrere geöffnete Datenbanken, wähle die gewünschte mit <code data-fixed="">--file</code> aus. Import und Bearbeitung aktualisieren jetzt den Code vorhandener Formulare und Berichte. Prüfe alte <code data-fixed="">Form_*.cls</code> und <code data-fixed="">Report_*.cls</code> vor dem Import. Fehlende Formulare und Berichte werden dadurch nicht angelegt. <a href="apps.html#apps-access">Access</a></td></tr>
  </tbody>
</table></div>
~~~

(upgrade-files)=
## Quellcode und Ordner

~~~{raw} html
<div class="table-wrap"><table>
  <thead><tr><th scope="col">Bereich und Version</th><th scope="col">Was sich für dich ändert</th></tr></thead>
  <tbody>
    <tr><td><strong>Klassen und Formulare</strong><br>0.6.0</td><td>Früher suchte der Import nach <code data-fixed="">Widget.cls.header</code>. Jetzt liest er <code data-fixed="">Widget.header</code> neben <code data-fixed="">Widget.cls</code>. Prüfe ältere Header, besonders <code data-fixed="">VB_PredeclaredId</code>. Bei unverändertem Header und ohne Attribute einzelner Elemente kann vba-edit eine Klasse direkt aktualisieren. Bei Änderungen an diesen Attributen kann es die Klasse weiterhin ersetzen. <a href="headers.html">Header-Modi</a></td></tr>
    <tr><td><strong>UserForms</strong><br>0.6.1</td><td>Fehlen die nötigen Header-Optionen, brechen der Export und der Start von <code data-fixed="">edit</code> jetzt <strong>vor dem Schreiben</strong> ab. Verwende vom ersten Export an <code data-fixed="">--in-file-headers</code> oder <code data-fixed="">--save-headers</code>. Seit 0.6.0 scheitert der Import einer <code data-fixed="">.frm</code>-Datei ohne Header und die UserForm bleibt erhalten. Exportiere sie erneut aus einer intakten Dokumentkopie.</td></tr>
    <tr><td><strong>Rubberduck-Ordner</strong><br>0.6.0</td><td>Kopiere und versioniere die <code data-fixed="">.frx</code> neben der zugehörigen <code data-fixed="">.frm</code>. Bei älteren Exporten sucht der Import auch im Stammordner. Der Unterordner bestimmt jetzt auch bei erneut importierten Klassen und Formularen die Annotation. Verschiebe Quellcode aus Ordnern mit führendem Punkt, damit Import und Bearbeitung ihn erfassen.</td></tr>
    <tr><td><strong>Start von <code data-fixed="">edit</code> mit Unterordnern</strong><br>0.6.0</td><td>Mit <code data-fixed="">--rubberduck-folders</code> exportierte <code data-fixed="">edit</code> beim Start die Module in Unterordnern erneut. Jetzt bleiben die vorhandenen Dateien erhalten, sofern der Header-Modus gleich bleibt und alle nötigen Dateien vorliegen. Willst du den aktuellen Stand aus Office übernehmen, sichere zuerst deine lokalen Änderungen und führe <code data-fixed="">export</code> aus.</td></tr>
    <tr><td><strong>Ordner- und Modulnamen</strong><br>0.6.1</td><td>Bei einem unsicheren <code data-fixed="">@Folder</code> oder einem unter Windows ungültigen Komponentennamen scheitert der Export des betroffenen Moduls. Verwende eine relative Annotation wie <code data-fixed="">'@Folder("Domain.Billing")</code>. Prüfe die Zusammenfassung, bevor du die übrigen Dateien verwendest. <a href="folders.html">Ordnerregeln</a></td></tr>
    <tr><td><strong>Zeichenkodierung</strong><br>0.6.0</td><td><code data-fixed="">--encoding</code> wandelt jetzt zwischen der Windows-Codepage und der Dateikodierung um. Mit <code data-fixed="">--detect-encoding</code> behält der Export die Kodierung jeder vorhandenen Datei bei und verwendet für neue Dateien die Windows-Codepage. Prüfe die Umlaute. Muss vba-edit eine Klasse oder eine UserForm vollständig importieren, kann ein Zeichen ausserhalb der Codepage den Import verhindern. <a href="encoding.html">Kodierung</a></td></tr>
    <tr><td><strong>Vorgabe der Kodierung</strong><br>0.6.1</td><td>Die Option <code data-fixed="">--encoding</code> hat jetzt Vorrang vor <code data-fixed="">detect_encoding = true</code> in der Konfiguration. Unbekannte Kodierungen und Umwandlungen wie <code data-fixed="">unicode-escape</code> sind unzulässig. vba-edit erkennt eine UTF-8-Markierung (BOM) auch bei anderer Windows-Codepage.</td></tr>
    <tr><td><strong>Fehlender Quellordner</strong><br>0.6.1</td><td>Fehlt der VBA-Ordner, bricht <code data-fixed="">import</code> jetzt ab. Prüfe bei einem Import per Skript das Arbeitsverzeichnis und <code data-fixed="">--vba-directory</code>.</td></tr>
  </tbody>
</table></div>
~~~

~~~{raw} html
<p>Der normale Befehl <code data-fixed="">edit</code> überträgt gespeicherte Dateiänderungen weiterhin nach Office. Löschst du eine überwachte Moduldatei, kannst du damit auch das Modul löschen. Die <a href="bidirectional.html">bidirektionale Bearbeitung</a> bleibt optional.</p>
~~~

(upgrade-refs)=
## Verweisdateien und Abgleich

~~~{raw} html
<div class="table-wrap"><table>
  <thead><tr><th scope="col">Bereich und Version</th><th scope="col">Was sich für dich ändert</th></tr></thead>
  <tbody>
    <tr><td><strong><code data-fixed="">--with-references</code></strong><br>0.6.0</td><td>Export und Import konnten früher ohne Übertragung der Verweise enden. Jetzt schreiben oder lesen sie <code data-fixed="">&lt;document&gt;_refs.toml</code> im VBA-Ordner, auch in Access. Prüfe alte Dateien vor dem Import. Lass die Option weg, wenn du nur Code übertragen willst. Wenn du während <code data-fixed="">edit</code> die Verweisdatei speicherst, sichert vba-edit hinzugefügte Verweise im Dokument.</td></tr>
    <tr><td><strong>Verweise in Access</strong><br>0.6.0</td><td>Die Befehle unter <code data-fixed="">references</code> funktionieren jetzt auch in Access. Brauchst du die Datenbank-Engine (DAO), prüfe vor dem Abgleich, ob sie in der Liste steht. Access führt sie als <code data-fixed="">INSTALLED</code>. Der Schutz für Standardverweise greift daher bei ihr nicht.</td></tr>
    <tr><td><strong>Eigene Verweislisten</strong><br>0.6.1</td><td><code data-fixed="">references import --sync</code> behandelte eine fehlende Liste früher wie eine leere Liste. Jetzt bricht der Abgleich bei fehlenden oder ungültigen Listen vor jeder Änderung ab. Gib für jeden Eintrag einen Namen an und entweder einen Pfad oder eine GUID mit nichtnegativen ganzen Zahlen für <code data-fixed="">major</code> und <code data-fixed="">minor</code>. Ein leerer Export mit vba-edit-Metadaten gilt weiterhin. Gib <code data-fixed="">references = []</code> ausserhalb aller Tabellen nur an, wenn du sämtliche Verweise ausser den Standardverweisen entfernen willst.</td></tr>
    <tr><td><strong>Andere Bibliotheksversionen</strong><br>0.6.1</td><td>Willst du nur Verweise hinzufügen, verwende <code data-fixed="">references import</code>. Der Befehl überspringt bereits installierte GUIDs unabhängig von der Version. Der Abgleich warnt jetzt bei einer Versionsabweichung, behält die installierte Version, überspringt das Entfernen und endet mit 1. Auch wenn das Hinzufügen scheitert, entfernt er nichts. Erfolgreiche Ergänzungen können bestehen bleiben. Bei einem Pfad kann vba-edit die installierte Datei auch bei abweichendem Bibliotheksnamen erkennen.</td></tr>
  </tbody>
</table></div>
~~~

~~~{raw} html
<div class="callout warn">
  <p><strong>Bevor du den Abgleich erzwingst</strong>, vergleiche die installierten Verweise mit der <a href="references.html">TOML-Datei</a>. <code data-fixed="">--force-overwrite</code> erlaubt das Entfernen trotz Versionsabweichung. Die Option lässt auch gefilterte Listen zu und erlaubt das Entfernen von Standardverweisen. Eine ungültige Liste oder ein fehlgeschlagenes Hinzufügen verhindert das Entfernen weiterhin.</p>
</div>
~~~

(upgrade-scripts)=
## Exitcodes für Skripte

~~~{raw} html
<div class="table-wrap"><table>
  <thead><tr><th scope="col">Bereich und Version</th><th scope="col">Was sich für dich ändert</th></tr></thead>
  <tbody>
    <tr><td><strong>Unvollständige Übertragung</strong><br>0.6.0</td><td>Bei einem fehlgeschlagenen Modul oder Verweis war früher Exitcode 0 möglich. <code data-fixed="">export</code>, der erste Export bei <code data-fixed="">edit</code>, <code data-fixed="">import</code> und <code data-fixed="">references import</code> melden solche Fehler jetzt mit 1, auch bei der Übertragung mit <code data-fixed="">--with-references</code>. Erfolgreiche Änderungen können schon gespeichert sein. Lies vor einem erneuten Versuch die Zusammenfassung.</td></tr>
    <tr><td><strong>Umgeleitete Ausgabe</strong><br>0.6.0</td><td>Ein Symbol, das die Ausgabekodierung nicht darstellen konnte, führte selbst nach abgeschlossener Arbeit zum Abbruch. Jetzt erscheint dafür ein Ersatzzeichen. Prüfe den Exitcode, statt nach einem Häkchen zu suchen. Auch die Einstellung <code data-fixed="">no_color</code> wirkt jetzt.</td></tr>
    <tr><td><strong>Zugriffsprüfung</strong><br>0.6.1</td><td><code data-fixed="">check</code> endet bei einem Fehler jetzt mit 1. <code data-fixed="">check all</code> überspringt fehlende Anwendungen und scheitert, wenn keine installiert ist oder eine installierte Anwendung die Prüfung nicht besteht. Prüfe eine bestimmte Anwendung einzeln, wenn dein Skript sie benötigt.</td></tr>
    <tr><td><strong>Rückfragen und Abbruch</strong><br>0.6.1</td><td>Fehlt bei einer Exportabfrage die Antwort oder erhält sie über eine Pipe eine leere oder ablehnende Antwort, ist der Exitcode jetzt 1. Ein interaktives «Nein» ergibt weiterhin 0. Bei <code data-fixed="">export</code> und <code data-fixed="">import</code> ergab Ctrl+C früher den Exitcode 0. Jetzt ist es 130, ebenso bei <code data-fixed="">references</code> und <code data-fixed="">check</code>. Beendest du eine <code data-fixed="">edit</code>-Sitzung ohne offene Änderungen, bleibt es bei 0. Siehe <a href="uc-auto.html#exit-codes">alle Exitcodes</a>.</td></tr>
  </tbody>
</table></div>
~~~

(upgrade-filter)=
## Falls du seit 0.6.0 Modulfilter verwendest

~~~{raw} html
<div class="callout warn">
  <p><strong>Prüfe gespeicherte Ausschlüsse vor dem ersten Import oder der ersten Bearbeitung.</strong> Mit Rubberduck-Ordnern konnte <code data-fixed="">--exclude "Vendor*"</code> in 0.6.0 auch <code data-fixed="">Vendor/Parser.bas</code> ausschliessen. In 0.6.1 bleibt <code data-fixed="">VendorParser.bas</code> ausgeschlossen, aber vba-edit verarbeitet jetzt <code data-fixed="">Vendor/Parser.bas</code>. Wenn du die Datei während einer einseitigen Bearbeitung speicherst oder löschst, kannst du dadurch das Modul in Office ändern oder löschen.</p>
</div>
~~~

~~~{raw} html
<p>Willst du sowohl Namen mit dem Präfix <code data-fixed="">Vendor</code> als auch den gesamten Ordner <code data-fixed="">Vendor</code> ausschliessen, verwende <code data-fixed="">--exclude "Vendor*" "Vendor/*"</code> oder trage beide Muster in deine TOML-Datei ein.</p>
~~~

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
rubberduck_folders = true
exclude = [<span class="s">"Vendor*"</span>, <span class="s">"Vendor/*"</span>]</pre>
</div>
~~~

~~~{raw} html
<p>Hast du weitere Ordner wie <code data-fixed="">VendorLegacy</code>, verwende als zweites Muster <code data-fixed="">Vendor*/*</code>. So schliesst du alle Ordner auf der obersten Ebene aus, deren Name mit <code data-fixed="">Vendor</code> beginnt.</p>
<p>In 0.6.0 konnte <code data-fixed="">--include "Util*"</code> die Datei <code data-fixed="">Utils/Formatting.bas</code> beim Import und bei der Überwachung auswählen, obwohl der Export sie übersprang. In 0.6.1 gelten in allen drei Fällen dieselben <a href="filter.html">Filterregeln</a>. Ein Muster ohne Schrägstrich gilt für Modul- und Dateinamen. Mit <code data-fixed="">--include "Utils/*"</code> wählst du den Ordner samt Unterordnern aus.</p>
~~~

~~~{raw} html
<p>Die vollständige Versionsgeschichte findest du im <a href="https://github.com/markuskiller/vba-edit/blob/main/CHANGELOG.md">Änderungsprotokoll</a>.</p>
~~~

## Ab welcher Version gibt es welche Funktion?

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Version</th><th>Neue Funktionen</th></tr></thead>
<tbody>
<tr><td>0.6.0</td><td>Bidirektionale Bearbeitung, Modulfilter</td></tr>
<tr><td>0.5.1</td><td>Konfigurationsgenerator (<code data-fixed="">config-gen</code>)</td></tr>
<tr><td>0.5.0</td><td><code data-fixed="">references</code>-Befehle, <code data-fixed="">--with-references</code>, <code data-fixed="">--skip-empty</code></td></tr>
<tr><td>0.4.4</td><td>Aufruf über <code data-fixed="">uvx</code></td></tr>
<tr><td>0.4.1</td><td>Ausführbare Windows-Dateien, farbige Ausgabe, <code data-fixed="">--keep-open</code></td></tr>
<tr><td>0.4.0</td><td>PowerPoint, <code data-fixed="">--in-file-headers</code>, <code data-fixed="">--rubberduck-folders</code>, Konfigurationsdateien, Sicherheitsabfragen, <code data-fixed="">check all</code></td></tr>
<tr><td>0.3.0</td><td>Access, <code data-fixed="">check</code></td></tr>
</tbody>
</table></div>
~~~
