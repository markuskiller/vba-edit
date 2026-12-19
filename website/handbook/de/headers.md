# Header und UserForms

~~~{raw} html
<p>Jedes VBA-Modul hat einen Header, den der VBA-Editor ausblendet. Er enthält eine Versionszeile, manchmal einen <code data-fixed="">BEGIN … END</code>-Block und Zeilen mit <code data-fixed="">Attribute VB_…</code>. Bei einem Standardmodul steht wenig im Header. Bei einer Klasse enthält er Einstellungen wie <code data-fixed="">VB_PredeclaredId</code>, bei einer UserForm die Verknüpfung mit ihrem Layout. Du bestimmst, wie vba-edit den Header speichert.</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Option</th><th>Inhalt der Codedatei</th><th>Speicherort des Headers</th><th>Geeignet für</th></tr></thead>
<tbody>
<tr><td><em>keine</em> (Standard)</td><td>nur Code</td><td>wird nicht gespeichert</td><td>Projekte, die nur Standardmodule und einfache Klassen enthalten.</td></tr>
<tr><td><code data-fixed="">--save-headers</code></td><td>nur Code</td><td><code data-fixed="">Name.header</code></td><td>Übersichtliche Codedateien mit separat gespeicherten Headern.</td></tr>
<tr><td><code data-fixed="">--in-file-headers</code></td><td>Header und Code</td><td>in derselben Datei</td><td>Vollständige Module in je einer Datei. Das eignet sich besonders für Git und die <a href="bidirectional.html">bidirektionale Bearbeitung</a>.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Die beiden Optionen schliessen sich gegenseitig aus. So sieht die Datei eines Klassenmoduls mit <code data-fixed="">--in-file-headers</code> aus.</p>
~~~

~~~{raw} html
<div class="term" data-cast="headers">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Export mit eingebetteten Headern und Ordnerstruktur</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers --rubberduck-folders
PS C:\Projects\budget&gt; Get-ChildItem src -Recurse -Name -File
PS C:\Projects\budget&gt; Get-Content src\Domain\Invoice.cls -TotalCount 12</pre>
</div>
~~~

## UserForms brauchen eine der beiden Optionen

~~~{raw} html
<p>Ohne Header lässt sich eine UserForm nicht wiederherstellen. Enthält dein Projekt UserForms und gibst du keine Header-Option an, brechen <code data-fixed="">export</code> und <code data-fixed="">edit</code> ab. Die Fehlermeldung fordert dich auf, <code data-fixed="">--in-file-headers</code> oder <code data-fixed="">--save-headers</code> anzugeben.</p>
~~~

~~~{raw} html
<ul>
<li>Bearbeite den Code in der <code data-fixed="">.frm</code>-Datei. Lass die <code data-fixed="">.frx</code>-Datei unverändert. Sie enthält Binärdaten und ist durch vba-edit schreibgeschützt. Ist sie beschädigt, funktioniert die UserForm nicht mehr.</li>
<li>Gestalte das Layout der UserForm im VBA-Editor. Führe danach erneut <code data-fixed="">export</code> aus, um das Layout in die Dateien zu übernehmen.</li>
</ul>
~~~

~~~{raw} html
<p>Access kennt keine UserForms. Access-Formulare sind ein eigener Objekttyp. vba-edit verarbeitet <a href="apps.html#apps-access">nur ihren Code</a>.</p>
~~~

## Header-Modus wechseln

~~~{raw} html
<p>Du kannst den Modus wechseln. In <code data-fixed="">vba_metadata.json</code> liest vba-edit nach, welchen Header-Modus du beim letzten Export verwendet hast. Hat sich der Modus geändert, exportiert vba-edit die Module erneut und entfernt überflüssige <code data-fixed="">.header</code>-Dateien. Wenn du einen <a href="filter.html">Modulfilter</a> verwendest, bleiben die <code data-fixed="">.header</code>-Dateien der ausgeschlossenen Module erhalten, weil die zugehörigen Codedateien sie weiterhin benötigen. <code data-fixed="">import</code> findet den Header an beiden Speicherorten und stellt das Modul in beiden Fällen mit denselben Attributen wieder her.</p>
~~~
