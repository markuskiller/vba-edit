# Versionen

~~~{raw} html
<p>Dieses Handbuch beschreibt vba-edit<!-- edition -->. Die Kennzeichnung <span class="badge new">0.6</span> weist auf Funktionen hin, die mit 0.6.0 hinzugekommen sind. Die vollständige Versionsgeschichte findest du im <a href="https://github.com/markuskiller/vba-edit/blob/main/CHANGELOG.md">Änderungsprotokoll</a>.</p>
~~~

## Änderungen in 0.6.1

Für Cloud-Dokumente prüft vba-edit die lokalen Pfade. Ordnerfilter brauchen einen Schrägstrich, zum Beispiel `Utils/*`. Bei einer fehlerhaften Konfiguration bricht der Befehl ab, bevor er ein Dokument öffnet. Ctrl+C führt beim Export, Import, Verwalten von Verweisen und Prüfen des Zugriffs zu Exitcode 130. Eine Bearbeitungssitzung endet damit regulär.

## Neu in 0.6.0

~~~{raw} html
<ul>
<li>Die <a href="bidirectional.html">bidirektionale Bearbeitung</a> ist experimentell. @russ-who hat die Synchronisierung beim Fokuswechsel beigesteuert.</li>
<li>Mit <code data-fixed="">--include</code> und <code data-fixed="">--exclude</code> kannst du <a href="filter.html">Module filtern</a>.</li>
<li><code data-fixed="">export</code> lässt ein bereits geöffnetes Dokument und die zugehörige Anwendung offen und unverändert.</li>
<li><code data-fixed="">import</code> zeigt zum Schluss eine Zusammenfassung an und gibt bei Fehlern einen Exitcode ungleich null zurück.</li>
<li>Klassenmodule werden nur neu importiert, wenn sich ihr Header geändert hat oder sie Attribute für einzelne Elemente enthalten.</li>
<li><code data-fixed="">import</code> und <code data-fixed="">edit</code> aktualisieren den Code von Access-Formularen und -Berichten.</li>
<li>UserForms bleiben beim Import in beiden Header-Modi erhalten. Separate <code data-fixed="">.header</code>-Dateien werden gefunden und die <code data-fixed="">.frx</code>-Datei folgt dem Formular in den jeweiligen Rubberduck-Ordner.</li>
<li>Du brauchst mindestens Python 3.11. Python 3.15 wird unterstützt.</li>
</ul>
~~~

(after-a4)=
## Korrekturen nach 0.6.0a4

Version 0.6.0 enthält alle folgenden Korrekturen.

~~~{raw} html
<ul>
<li>Die <a href="references.html"><code data-fixed="">references</code>-Befehle</a> und <code data-fixed="">--with-references</code> funktionieren mit Access.</li>
<li>Ein <code data-fixed="">references</code>-Befehl lässt ein bereits geöffnetes Dokument offen.</li>
<li><a href="references.html#with-references"><code data-fixed="">--with-references</code></a> funktioniert bei <code data-fixed="">export</code> und <code data-fixed="">import</code>.</li>
<li><code data-fixed="">powerpoint-vba export</code> schliesst die Präsentation, die es selbst geöffnet hat.</li>
<li>Mit <code data-fixed="">no_color = true</code> in der <a href="config.html">Konfigurationsdatei</a> schaltest du die Farben aus.</li>
<li>Du kannst <a href="config.html#placeholders"><code data-fixed="">{config.path}</code></a> in <code data-fixed="">file</code> verwenden. <code data-fixed="">{file.path}</code> bezeichnet immer den Ordner, aus dem das Dokument geöffnet wird.</li>
<li>Eine verständliche Meldung weist auf eine zweite Excel-Arbeitsmappe mit demselben Dateinamen hin.</li>
<li>Zeichen wie ✓ führen beim Weiterleiten oder Umleiten der Ausgabe nicht mehr zum Abbruch des Befehls.</li>
<li>Die bidirektionale Synchronisierung überspringt Code, den Office seit dem letzten Speichern als unverändert meldet.</li>
<li><a href="check.html"><code data-fixed="">check</code></a> arbeitet in einem temporären Ordner. Der Befehl lässt vorhandene Dateien wie <code data-fixed="">test.accdb</code> und <code data-fixed="">test.xlsm</code> im aktuellen Ordner unberührt und bereits geöffnete Anwendungen offen.</li>
<li>Kann vba-edit eine <a href="config.html">Konfigurationsdatei</a> nicht lesen, bricht der Befehl ab. So läuft er nicht versehentlich mit den Standardeinstellungen weiter.</li>
<li>Schlägt der Import einer neuen Fassung fehl, wird das bisherige Klassenmodul oder die bisherige UserForm <a href="import.html">wiederhergestellt</a>, bei Formularen einschliesslich Layout.</li>
<li>Beim Wechsel des Header-Modus bleiben die <code data-fixed="">.header</code>-Dateien der vom <a href="filter.html">Modulfilter</a> ausgeschlossenen Module unverändert.</li>
<li><a href="encoding.html"><code data-fixed="">--encoding</code></a> konvertiert zwischen der Zeichenkodierung der Dateien und der Codepage des VBA-Editors. <code data-fixed="">--detect-encoding</code> erkennt die Kodierung für jede Datei einzeln.</li>
<li>Schlägt die Verarbeitung eines Moduls oder Verweises fehl, geben <code data-fixed="">export</code> und <code data-fixed="">references import</code> einen Exitcode ungleich null zurück. Das gilt auch mit <code data-fixed="">--with-references</code>.</li>
<li>Eine neue Klasse mit separater <code data-fixed="">.header</code>-Datei übernimmt die Attribute aus dieser Datei.</li>
<li>Auch bei UserForms und erneut importierten Klassen entspricht die Annotation für den <a href="folders.html">Rubberduck-Ordner</a> dem Ordner der Datei.</li>
<li>Verweise, die du während einer Bearbeitungssitzung über die Verweisdatei hinzufügst, werden mit dem Dokument gespeichert.</li>
</ul>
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
