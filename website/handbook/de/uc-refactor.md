# Code offline überarbeiten und gezielt importieren

~~~{raw} html
<p class="who">Du planst eine längere Überarbeitung</p>
~~~

<!-- setup -->

Dafür brauchst du keine laufende Sitzung. Exportiere den Code und schliesse Office. Jetzt kannst du dir Zeit nehmen und über alle Module hinweg suchen und ersetzen. Wenn du fertig bist, importierst du das Ergebnis wieder.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers
<span class="c"># … bearbeiten, umbenennen, neu ordnen. Office kann geschlossen bleiben …</span>
<span class="p">PS&gt; </span>excel-vba import -f Budget.xlsm --vba-directory src</pre>
~~~

~~~{raw} html
<p>Hast du in einem grossen Projekt nur wenige Module geändert, kannst du gezielt diese Module importieren <span class="badge new">0.6</span>. Das geht schneller und lässt den Rest des Dokuments unverändert.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import -f Budget.xlsm --vba-directory src --include "mod_10*.bas" helper.cls</pre>
~~~

~~~{raw} html
<p>Prüfe die Zusammenfassung am Ende der Ausgabe. Öffne dann den VBA-Editor und wähle <em>Debuggen › Kompilieren</em>. Auch wenn der überarbeitete Code im Texteditor fehlerfrei aussieht, kann das Kompilieren scheitern.</p>
~~~
