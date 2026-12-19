# export

<!-- setup -->

Schreibt jedes Modul einmalig in eine eigene Datei. Verwende den Befehl für den ersten Export, vor einem Commit oder um Änderungen aus dem VBA-Editor zu übernehmen.

~~~{raw} html
<div class="synopsis"><b>excel-vba export</b> [-f FILE] [--vba-directory DIR]
    [--save-headers | --in-file-headers] [--save-metadata]
    [--rubberduck-folders] [--include PATTERN …] [--exclude PATTERN …]
    [--encoding ENC | --detect-encoding] [--with-references]
    [--skip-empty] [--keep-open] [--open-folder] [--force-overwrite]
    [--conf FILE] [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<dl class="opts">
<div><dt>--skip-empty</dt><dd>Überspringt Module ohne Code. Das ist praktisch bei Arbeitsmappen mit Dutzenden leeren Blattmodulen.</dd></div>
<div><dt>--keep-open</dt><dd>Lässt das Dokument nach dem Export geöffnet, damit du das Ergebnis prüfen kannst. Ohne diese Option schliesst vba-edit das Dokument wieder, wenn es dieses selbst geöffnet hat.</dd></div>
<div><dt>--open-folder</dt><dd>Öffnet nach dem Export den Zielordner im Datei-Explorer.</dd></div>
<div><dt>--force-overwrite</dt><dd>Überspringt die <a href="safety.html">Sicherheitsabfragen</a>. Für Skripte vorgesehen.</dd></div>
<div><dt>--save-metadata <small>-m</small></dt><dd>Speichert <code data-fixed="">vba_metadata.json</code> im selben Ordner wie den Code (siehe <a href="files.html">Dateien auf dem Datenträger</a>).</dd></div>
</dl>
~~~

~~~{raw} html
<p>Enthält der Ordner bereits VBA-Dateien, bittet dich der Befehl <code data-fixed="">export</code> vor dem Überschreiben um Bestätigung. Wie das aussieht, siehst du unter <a href="safety.html">Sicherheitsabfragen</a>.</p>
~~~

(export-result)=
## Ergebnis und Exitcode

~~~{raw} html
<p>Lässt sich ein Modul nicht exportieren, schreibt vba-edit die übrigen Module trotzdem in Dateien. Der Vorgang endet dann mit einer Meldung wie <code data-fixed="">1 of 5 VBA components could not be exported: Broken</code> und einem Exitcode ungleich 0. Eine Sitzung mit <code data-fixed="">edit</code> startet in diesem Fall nicht. Behebe die Ursache oder schliesse das Modul mit <a href="filter.html"><code data-fixed="">--exclude</code></a> aus.</p>
~~~

~~~{raw} html
<p class="muted">Bis einschliesslich 0.6.0a4 protokolliert vba-edit den Fehler für das betroffene Modul und beendet den Export trotzdem mit Exitcode 0, selbst wenn sich kein einziges Modul exportieren liess. Prüfe die Ausgabe, bevor du dich auf die Dateien verlässt. Erst <a href="versions.html#after-a4">nach 0.6.0a4</a> zeigt auch der Exitcode den Fehler an.</p>
~~~
