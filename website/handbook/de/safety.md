# Sicherheitsabfragen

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

Bevor vba-edit Änderungen vornimmt, bei denen Daten verloren gehen könnten, fragt es dich um Bestätigung. Einige Vorgänge lässt es gar nicht erst zu.

~~~{raw} html
<dl class="opts"><div><dt>Vorhandene Dateien</dt><dd><code>export</code> zählt die VBA-Dateien im Ordner und fragt vor dem Überschreiben nach. Die Standardantwort ist «Nein».</dd></div><div><dt>Wechsel des Header-Modus</dt><dd>Ändert sich die Header-Option, weist vba-edit darauf hin, exportiert die Module erneut und entfernt überflüssige <code data-fixed="">.header</code>-Dateien.</dd></div><div><dt>UserForms ohne Header</dt><dd>Ohne Header-Option werden sie nicht exportiert. Beim Import gibt es keine entsprechende Prüfung; siehe <a href="import.html">Warnung zum Import</a>.</dd></div></dl>
~~~

## --force-overwrite

~~~{raw} html
<p>In Skripten kannst du mit <code data-fixed="">--force-overwrite</code> die Rückfragen automatisch bestätigen und den Vorgang fortsetzen. Die Prüfung der UserForms bleibt aktiv.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --force-overwrite</pre>
~~~

Ohne diese Option nimmt vba-edit «Nein» als Antwort an, wenn keine interaktive Rückfrage möglich ist. In diesem Fall exportiert es nichts.
