# Exportierte Dateien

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

Für jede Komponente des VBA-Projekts legt vba-edit eine gleichnamige Datei an.

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Im VBA-Projekt</th><th>Datei</th><th>Hinweise</th></tr></thead>
<tbody>
<tr><td>Standardmodul</td><td><code data-fixed="">Name.bas</code></td><td></td></tr>
<tr><td>Klassenmodul</td><td><code data-fixed="">Name.cls</code></td><td></td></tr>
<tr><td>UserForm</td><td><code data-fixed="">Name.frm</code> + <code data-fixed="">Name.frx</code></td><td>Die Datei <code data-fixed="">.frx</code> enthält das Layout in Binärform. Für den Export brauchst du eine <a href="headers.html">Header-Option</a>.</td></tr>
<tr><td>Dokumentmodul</td><td><code data-fixed="">Name.cls</code></td><td><code data-fixed="">ThisWorkbook</code>, Tabellenblattmodule, <code data-fixed="">ThisDocument</code>, Folienmodule sowie in Access der Code für <code data-fixed="">Form_…</code> und <code data-fixed="">Report_…</code>.</td></tr>
</tbody>
</table></div>
~~~

Hier siehst du, welche Dateien beim Export der Beispielarbeitsmappe aus diesem Handbuch entstehen.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src</pre>
~~~

~~~{raw} html
<div class="tree"><span class="d">src\</span>
├── Helpers.bas
├── Invoice.cls
├── Reporting.bas
├── Sheet1.cls
└── ThisWorkbook.cls</div>
~~~

Je nach gewählten Optionen findest du im selben Ordner weitere Dateien und Unterordner.

~~~{raw} html
<dl class="opts">
<div><dt>Name.header</dt><dd>Die Option <a href="headers.html"><code data-fixed="">--save-headers</code></a> speichert hier den Modulheader mit der Versionszeile und den Attributen. Beim Import wird diese Datei in 0.5.1 nicht gelesen.</dd></div>
<div><dt>vba_metadata.json</dt><dd>Diese Datei entsteht mit <code data-fixed="">--save-metadata</code> und automatisch bei jedem Export von UserForms. Sie enthält das Quelldokument, das Exportdatum, den Header-Modus sowie die Zeichenkodierung und den Typ jedes Moduls. Anhand dieser Angaben erkennt vba-edit, wenn du den Header-Modus wechselst.</dd></div>
<div><dt>&lt;document&gt;_refs.toml</dt><dd>Die Option <a href="references.html#with-references"><code data-fixed="">--with-references</code></a> speichert hier die Bibliotheksverweise des Projekts.</dd></div>
</dl>
~~~

~~~{raw} html
<p><strong>Speicherort.</strong> Standardmässig speichert vba-edit die Dateien im selben Ordner wie das Dokument. Mit <code data-fixed="">--vba-directory DIR</code> wählst du einen anderen Ordner. Falls nötig, legt ihn vba-edit an. Relative Pfade beziehen sich auf den Ordner, in dem du den Befehl ausführst. Der Pfad darf <a href="config.html#placeholders">Platzhalter</a> wie <code data-fixed="">{file.name}</code> enthalten.</p>
~~~

~~~{raw} html
<p><strong>Dokumentmodule in anderen Sprachen.</strong> Office benennt diese Module je nach Anzeigesprache. So heisst <code data-fixed="">ThisWorkbook</code> auf Deutsch <code data-fixed="">DieseArbeitsmappe</code> und auf Französisch <code data-fixed="">CeClasseur</code>. Tabellenblätter heissen etwa <code data-fixed="">Tabelle1</code> oder <code data-fixed="">Feuil1</code>. vba-edit erkennt die gängigen Namen in verschiedenen Sprachen. Bei anderen Namen orientiert es sich am Modulheader. Das ist ein weiterer Grund, <code data-fixed="">--in-file-headers</code> zu verwenden.</p>
~~~
