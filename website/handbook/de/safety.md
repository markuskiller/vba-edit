# Sicherheitsabfragen

<!-- setup -->

Bevor vba-edit Änderungen vornimmt, bei denen Daten verloren gehen könnten, fragt es dich um Bestätigung. Einige Vorgänge lässt es gar nicht erst zu.

~~~{raw} html
<div class="term" data-cast="safety">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Überschreiben beim Export zuerst ablehnen, dann mit neuem Header-Modus bestätigen</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba export -f Budget.xlsm --vba-directory src --save-headers
PS C:\Projects\budget&gt; excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers</pre>
</div>
~~~

~~~{raw} html
<dl class="opts">
<div><dt>Vorhandene Dateien</dt><dd><code data-fixed="">export</code> zählt die VBA-Dateien im Ordner und fragt dich, bevor es sie überschreibt. Die Standardantwort ist «Nein».</dd></div>
<div><dt>Wechsel des Header-Modus</dt><dd>Wenn du eine andere Header-Option als beim letzten Export verwendest, weist dich vba-edit darauf hin, exportiert die Module erneut und entfernt überflüssige <code data-fixed="">.header</code>-Dateien.</dd></div>
<div><dt>UserForms ohne Header</dt><dd>Fehlt die nötige Header-Option, brechen der Export und die Synchronisation in eine Richtung ab, bevor vba-edit Module schreibt. Mehr dazu erfährst du unter <a href="headers.html">Header und UserForms</a>.</dd></div>
<div><dt>Fehlgeschlagene Aktualisierungen</dt><dd>Bricht der Vorgang beim Ersetzen von Modulcode ab, stellt vba-edit den bisherigen Code wieder her. So bleibt das Modul nicht leer. Wenn vba-edit ein Klassenmodul oder eine UserForm vollständig ersetzt, erstellt es zuerst eine Kopie. Scheitert der Import der neuen Version, stellt es die Kopie wieder her (<a href="versions.html#after-a4">nach 0.6.0a4</a>).</dd></div>
</dl>
~~~

## --force-overwrite

~~~{raw} html
<p>In Skripten kannst du mit <code data-fixed="">--force-overwrite</code> die Rückfragen automatisch bestätigen und den Vorgang fortsetzen. Die Prüfung der UserForms bleibt aktiv.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --force-overwrite</pre>
~~~

Kann vba-edit keine Antwort lesen, exportiert es nichts und endet mit Exitcode 1. Bei der Synchronisation in eine Richtung bleiben vorhandene Quelldateien auch ohne Rückfrage erhalten, solange sich der Header-Modus nicht ändert.
