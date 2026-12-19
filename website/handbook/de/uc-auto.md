# Skripte und Automatisierung

~~~{raw} html
<p class="who">Du möchtest vba-edit in einem Skript verwenden</p>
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

Auf einem Windows-Rechner mit installiertem Office kannst du die Befehle ohne Benutzereingaben ausführen.

~~~{raw} html
<div class="callout warn"><p>Speichere und schliesse das Dokument zuerst. In 0.5.1 kann der Export ungespeicherte Änderungen verwerfen. Sichere den Quellordner, bevor du <code data-fixed="">--force-overwrite</code> verwendest.</p></div>
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers --force-overwrite --no-color
<span class="p">PS&gt; </span>git diff --quiet -- src; if ($LASTEXITCODE -ne 0) { Write-Host "Workbook and repository differ" }</pre>
<div data-only="excel word powerpoint">
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm; if ($LASTEXITCODE -ne 0) { throw "Broken references" }</pre>
</div>
<div class="callout warn" data-only="access" hidden=""><p>In 0.5.1 funktionieren die <code data-fixed="">references</code>-Befehle in Access nicht. Prüfe die Verweise im VBA-Editor.</p></div>
~~~

~~~{raw} html
<ul><li><code data-fixed="">--force-overwrite</code> bestätigt Rückfragen, <code data-fixed="">--no-color</code> hält Protokolle frei von Farbcodes und <code data-fixed="">--logfile</code> protokolliert die Details.</li><li>Die Exitcodes sind in dieser Version nur eingeschränkt aussagekräftig. <code>references validate</code> gibt bei fehlerhaften Verweisen 1 zurück, ebenso jeder Befehl, der gar nicht ausgeführt werden kann. <code>export</code> und <code>import</code> enden auch bei Modulfehlern mit 0. Lass das Skript Ausgabe oder Logdatei nach <code data-fixed="">Failed to</code> durchsuchen.</li><li>Auf gehosteten CI-Runnern ist Office selten installiert. Nutze deinen eigenen Build-Rechner oder eine geplante Aufgabe. Die Office-Automatisierung erfordert eine angemeldete Desktopsitzung.</li></ul>
~~~

Mit dem Vergleich nach dem Export erkennst du schnell, ob jemand ein Makro in der Arbeitsmappe geändert hat, ohne die Änderung ins Repository zu übernehmen.
