# export

~~~{raw} html
<div aria-label="Deine Umgebung" class="setup" role="group">
<span class="setup-label">Deine Umgebung</span>
<span aria-label="Office-Anwendung" class="seg" role="group">
<button data-tool="excel" type="button"><i class="dot"></i>Excel</button>
<button data-tool="word" type="button"><i class="dot"></i>Word</button>
<button data-tool="powerpoint" type="button"><i class="dot"></i>PowerPoint</button>
<button data-tool="access" type="button"><i class="dot"></i>Access</button>
</span>
<span aria-label="Aufruf" class="seg" role="group">
<button data-run="uvx" type="button">uvx</button><button data-run="installed" type="button">installiert</button>

<button data-run="exe" type="button">.exe</button>
</span>
<span class="setup-hint">Die Befehle passen sich deiner Auswahl an. Die Beispiele zeigen Excel.</span>
</div>
~~~

Schreibt jedes Modul einmalig in eine eigene Datei. Verwende den Befehl für den ersten Export, vor einem Commit oder um Änderungen aus dem VBA-Editor zu übernehmen.

~~~{raw} html
<div class="synopsis"><b>excel-vba export</b> [-f FILE] [--vba-directory DIR]
    [--save-headers | --in-file-headers] [--save-metadata]
    [--rubberduck-folders] [--encoding ENC | --detect-encoding]
    [--with-references] [--skip-empty] [--keep-open] [--open-folder]
    [--force-overwrite] [--conf FILE] [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<dl class="opts">
<div><dt>--skip-empty</dt><dd>Überspringt Module ohne Code. Das ist praktisch bei Arbeitsmappen mit Dutzenden leeren Blattmodulen.</dd></div>
<div><dt>--keep-open</dt><dd>Lässt das Dokument nach dem Export geöffnet, damit du das Ergebnis prüfen kannst. Ohne diese Option wird das Dokument ohne Speichern geschlossen, auch wenn es bereits geöffnet war (siehe <a href="document.html">Dokumentauswahl</a>).</dd></div>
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
<p>Kann ein Modul nicht exportiert werden, protokolliert vba-edit <code data-fixed="">Failed to export component …</code> und schreibt die übrigen Module. Der Exitcode bleibt 0, selbst wenn sich kein einziges Modul exportieren liess. Prüfe die Ausgabe, bevor du dich auf die Dateien verlässt.</p>
~~~
