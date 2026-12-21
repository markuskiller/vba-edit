# Skripte und Automatisierung

~~~{raw} html
<p class="who">Du möchtest vba-edit in einem Skript verwenden</p>
~~~

<!-- setup -->

Auf einem Windows-Rechner mit installiertem Office kannst du die Befehle ohne Benutzereingaben ausführen.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers --force-overwrite --no-color
<span class="p">PS&gt; </span>if ($LASTEXITCODE -ne 0) { throw "Export gestoppt (Exitcode $LASTEXITCODE)" }
<span class="p">PS&gt; </span>git diff -- src
<span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm
<span class="p">PS&gt; </span>if ($LASTEXITCODE -ne 0) { throw "Verweisprüfung gestoppt (Exitcode $LASTEXITCODE)" }</pre>
~~~

~~~{raw} html
<ul>
<li><code data-fixed="">--force-overwrite</code> bestätigt die Rückfragen automatisch, <code data-fixed="">--no-color</code> hält die Protokolle frei von Farbcodes und <code data-fixed="">--logfile</code> schreibt die Details in eine Datei.</li>
<li>Auf gehosteten CI-Runnern ist Office selten installiert. Nutze dafür deinen eigenen Build-Rechner oder richte eine geplante Aufgabe ein. Die Office-Automatisierung setzt eine angemeldete Desktopsitzung voraus.</li>
</ul>
~~~

(exit-codes)=
## Exitcodes

~~~{raw} html
<p>Prüfe <code data-fixed="">$LASTEXITCODE</code> direkt nach jedem vba-edit-Befehl, bevor du Git oder ein anderes Programm aufrufst. Scheitert die Übertragung oder brichst du sie ab, können einzelne Änderungen bereits gespeichert sein. Prüfe die Dateien vor einem Commit oder einem erneuten Versuch.</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
  <thead><tr><th scope="col">Code</th><th scope="col">Bedeutung</th></tr></thead>
  <tbody>
    <tr><th scope="row">0</th><td>Der Befehl war erfolgreich. Auch wenn du eine <code data-fixed="">edit</code>-Sitzung ohne offene Änderungen mit Ctrl+C beendest oder einen Export interaktiv ablehnst, ist der Exitcode 0.</td></tr>
    <tr><th scope="row">1</th><td>Der Vorgang ist fehlgeschlagen, etwa bei einem unvollständigen Import oder wenn <code data-fixed="">references validate</code> fehlerhafte Verweise findet. Auch eine <a href="bidirectional.html">bidirektionale Sitzung</a> endet mit 1, wenn Änderungen pausiert oder ausstehend sind oder ein Lesefehler fortbesteht.</td></tr>
    <tr><th scope="row">2</th><td>Die Befehlszeile ist ungültig. Prüfe, ob eine Option unbekannt ist oder ein Argument fehlt.</td></tr>
    <tr><th scope="row">130</th><td>Ctrl+C hat <code data-fixed="">export</code>, <code data-fixed="">import</code>, <code data-fixed="">references</code> oder <code data-fixed="">check</code> unterbrochen.</td></tr>
  </tbody>
</table></div>
~~~

~~~{raw} html
<p>Passt du ein Skript an? Hier siehst du, <a href="versions.html#upgrade-scripts">welche Exitcodes sich geändert haben</a>.</p>
~~~
