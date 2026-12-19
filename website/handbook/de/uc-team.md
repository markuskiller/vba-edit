# Eine gemeinsame Konfiguration für das Team

~~~{raw} html
<p class="who">Du arbeitest mit anderen am selben VBA-Projekt</p>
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

Zwei kleine Dateien im Repository sorgen dafür, dass alle im Team nach dem Auschecken mit denselben Einstellungen arbeiten. Die eine enthält die Optionen für vba-edit, die andere die Bibliotheksverweise des Projekts.

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
file = <span class="s">"Budget.xlsm"</span>
vba_directory = <span class="s">"src"</span>
in_file_headers = true</pre>
</div>
~~~

~~~{raw} html
<p>Dank der relativen Pfade funktioniert die Datei unabhängig davon, wohin du das Repository klonst. vba-edit löst die Pfade relativ zum aktuellen Arbeitsverzeichnis auf. Führe die folgenden kurzen Befehle deshalb wie alle im Team im Stammverzeichnis des Repositorys aus.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import --conf vba-config.toml     <span class="c"># after pulling: bring the <span data-app-noun="">workbook</span> up to date</span>
<span class="p">PS&gt; </span>excel-vba edit --conf vba-config.toml       <span class="c"># while working</span></pre>
~~~

~~~{raw} html
<p>Die Bibliotheksverweise stehen in einer eigenen Datei. Wer eine Bibliothek hinzufügt, exportiert die Liste und committet sie; die übrigen Teammitglieder importieren sie nach dem Pull. Speichere und schliesse die Arbeitsmappe vor diesen Befehlen, weil sie <a href="references.html">das Dokument ohne Speichern schliessen</a>.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references export -f Budget.xlsm -r refs.toml --no-default
<span class="p">PS&gt; </span>excel-vba references import -f Budget.xlsm -r refs.toml
<span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm   <span class="c"># is every library there on this machine?</span></pre>
~~~

~~~{raw} html
<p>Neue Teammitglieder müssen die Bibliotheken unter Extras › Verweise nicht mehr von Hand auswählen.</p>
~~~
