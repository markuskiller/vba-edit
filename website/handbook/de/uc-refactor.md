# Code offline überarbeiten und anschliessend importieren

~~~{raw} html
<p class="who">Du planst eine längere Überarbeitung</p>
~~~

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

Dafür brauchst du keine laufende Sitzung. Exportiere den Code und schliesse Office. Jetzt kannst du dir Zeit nehmen und über alle Module hinweg suchen und ersetzen. Wenn du fertig bist, importierst du das Ergebnis wieder.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers
<span class="c"># … bearbeiten, umbenennen, neu ordnen. Office kann geschlossen bleiben …</span>
<span class="p">PS&gt; </span>excel-vba import -f Budget.xlsm --vba-directory src</pre>
~~~

~~~{raw} html
<p>Prüfe die Ausgabe auf Dateien, deren Import fehlgeschlagen ist. Öffne dann den VBA-Editor und wähle Debuggen › Kompilieren. Auch wenn der überarbeitete Code im Texteditor fehlerfrei aussieht, kann das Kompilieren scheitern.</p>
~~~
