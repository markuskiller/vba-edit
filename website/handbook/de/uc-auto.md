# Skripte und Automatisierung

~~~{raw} html
<p class="who">Du möchtest vba-edit in einem Skript verwenden</p>
~~~

<!-- setup -->

Auf einem Windows-Rechner mit installiertem Office kannst du die Befehle ohne Benutzereingaben ausführen.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers --force-overwrite --no-color
<span class="p">PS&gt; </span>git diff --quiet -- src; if ($LASTEXITCODE -ne 0) { Write-Host "Workbook and repository differ" }
<span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm; if ($LASTEXITCODE -ne 0) { throw "Broken references" }</pre>
~~~

~~~{raw} html
<ul>
<li><code data-fixed="">--force-overwrite</code> bestätigt die Rückfragen automatisch, <code data-fixed="">--no-color</code> hält die Protokolle frei von Farbcodes und <code data-fixed="">--logfile</code> schreibt die Details in eine Datei.</li>
<li><code data-fixed="">import</code> liefert einen Exit-Code ungleich null, wenn der Import einer Datei fehlschlägt <span class="badge new">0.6</span>. Dasselbe gilt für <code data-fixed="">export</code>, wenn sich ein Modul nicht schreiben lässt (<a href="versions.html#after-a4">nach 0.6.0a4</a>). <code data-fixed="">references validate</code> liefert bei fehlerhaften Verweisen den Exit-Code 1. <code data-fixed="">references import</code> liefert ebenfalls 1, wenn sich ein Verweis nicht hinzufügen lässt (<a href="versions.html#after-a4">nach 0.6.0a4</a>).</li>
<li>Auf gehosteten CI-Runnern ist Office selten installiert. Nutze dafür deinen eigenen Build-Rechner oder richte eine geplante Aufgabe ein. Die Office-Automatisierung setzt eine angemeldete Desktopsitzung voraus.</li>
</ul>
~~~

Mit dem Vergleich nach dem Export erkennst du schnell, ob jemand ein Makro in der Arbeitsmappe geändert hat, ohne die Änderung ins Repository zu übernehmen.
