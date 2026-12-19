# Eine gemeinsame Konfiguration für das Team

~~~{raw} html
<p class="who">Du arbeitest mit anderen am selben VBA-Projekt</p>
~~~

<!-- setup -->

Zwei kleine Dateien im Repository sorgen dafür, dass alle im Team nach dem Auschecken mit denselben Einstellungen arbeiten. Die eine enthält die Optionen für vba-edit, die andere die Bibliotheksverweise des Projekts.

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
file = <span class="s">"Budget.xlsm"</span>
vba_directory = <span class="s">"src"</span>
in_file_headers = true
rubberduck_folders = true
with_references = true</pre>
</div>
~~~

~~~{raw} html
<p>Dank der relativen Pfade funktioniert die Datei unabhängig davon, wohin du das Repository klonst. vba-edit löst die Pfade relativ zum aktuellen Arbeitsverzeichnis auf. Führe die folgenden kurzen Befehle deshalb wie alle im Team im Stammverzeichnis des Repositorys aus. Möchtest du sie aus einem beliebigen Verzeichnis starten, setze beiden Pfaden <a href="config.html#placeholders"><code data-fixed="">{config.path}</code></a> voran.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import --conf vba-config.toml     <span class="c"># nach dem Pull die <span data-app-noun="">Excel-Datei</span> aktualisieren</span>
<span class="p">PS&gt; </span>excel-vba edit --conf vba-config.toml       <span class="c"># während der Arbeit</span>
<span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm <span class="c"># Sind auf diesem Rechner alle Bibliotheken vorhanden?</span></pre>
~~~

~~~{raw} html
<p>Wenn du <code data-fixed="">with_references</code> aktivierst, speichert vba-edit die Verweise in <code data-fixed="">src\<span data-doc-stem="">Budget</span>_refs.toml</code> und stellt sie beim Import wieder her. Neue Teammitglieder müssen die Bibliotheken unter <em>Extras › Verweise</em> nicht mehr von Hand auswählen.</p>
~~~
