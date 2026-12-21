# Protokolle und Farben

~~~{raw} html
<dl class="opts">
<div><dt>--verbose <small>-v</small></dt><dd>Zeigt die aktiven Optionen, aufgelösten Pfade, Entscheidungen zu jedem Modul und bei Fehlern den vollständigen Aufrufstapel an.</dd></div>
<div><dt>--logfile [FILE] <small>-l</small></dt><dd>Schreibt zusätzlich ein ausführliches Protokoll in eine Datei. Ohne Dateinamen legt vba-edit die Datei <code data-fixed="">vba_edit.log</code> im aktuellen Verzeichnis an. Der Name darf <a href="config.html#placeholders">Platzhalter</a> enthalten.</dd></div>
<div><dt>--no-color <small>--no-colour</small></dt><dd>Schaltet die farbige Ausgabe aus.</dd></div>
</dl>
~~~

~~~{raw} html
<p>Im Terminal erscheinen Erfolgsmeldungen in Grün, Warnungen in Gelb und Fehler in Rot. Pfade und technische Begriffe sind hervorgehoben. Wenn du die Ausgabe umleitest oder über eine Pipe weitergibst, lässt vba-edit die Farben automatisch weg. Das gilt auch, wenn die Umgebungsvariable <code data-fixed="">NO_COLOR</code> gesetzt ist.</p>
~~~
