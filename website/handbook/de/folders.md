# Rubberduck-Ordner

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

~~~{raw} html
<p>Der VBA-Editor zeigt alle Module in einer flachen Liste an. Mit dem Add-in <a href="https://rubberduckvba.com/">Rubberduck</a> hat sich eine Konvention zur Gliederung der Module etabliert. Ein Kommentar am Anfang des Moduls gibt den Ordner an.</p>
~~~

~~~{raw} html
<pre data-fixed=""><span class="c">'@Folder("Domain.Billing")</span>
<span class="k">Option Explicit</span></pre>
~~~

~~~{raw} html
<p>Mit <code data-fixed="">--rubberduck-folders</code> legt vba-edit die entsprechenden Verzeichnisse an. Punkte trennen die Ordnerebenen. Das Modul aus dem Beispiel landet also im Unterordner <code data-fixed="">Domain\Billing\</code> deines VBA-Ordners. Module ohne Ordnerangabe bleiben direkt im VBA-Ordner. Du brauchst Rubberduck dafür nicht zu installieren.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --rubberduck-folders --in-file-headers</pre>
~~~

~~~{raw} html
<div class="tree"><span class="d">src\</span>
├── <span class="d">Domain\</span>
│   └── Invoice.cls        <span class="n">'@Folder("Domain")</span>
├── <span class="d">Reports\</span>
│   └── Reporting.bas      <span class="n">'@Folder("Reports")</span>
├── <span class="d">Shared\</span>
│   └── Helpers.bas        <span class="n">'@Folder("Shared")</span>
├── Sheet1.cls             <span class="n">keine Ordnerangabe</span>
└── ThisWorkbook.cls       <span class="n">keine Ordnerangabe</span></div>
~~~

~~~{raw} html
<ul><li>Schreibe <code data-fixed="">'@Folder("A.B")</code> oder <code data-fixed="">'@Folder "A.B"</code> in die Kommentarzeilen am Anfang des Moduls. Gross- und Kleinschreibung spielen keine Rolle; der Name steht in Anführungszeichen.</li><li>Bei Standard- und Dokumentmodulen sowie Klassen ohne Header in der Datei funktioniert die Zuordnung in beide Richtungen. <code>import</code> und <code>edit</code> schreiben die zur Lage der Datei passende Annotation ins Modul und ersetzen eine abweichende Angabe. Verschiebe die Datei, um das Modul zu verschieben. Die Datei selbst bleibt unverändert; beim nächsten Export gelangt die neue Angabe in die Datei.</li><li>Bei UserForms und Klassen mit Header in der Datei gilt die Annotation in der Datei, nicht deren Ordner. Ändere zum Verschieben die Annotation.</li><li>Verwende die Option durchgehend: Beim Importieren und Bearbeiten durchsucht vba-edit nur damit auch die Unterordner.</li></ul>
~~~

~~~{raw} html
<div class="callout warn"><p class="callout-title">Zwei Einschränkungen in 0.5.1</p><p>Bei UserForms mit <code data-fixed="">@Folder</code>-Annotation liegt die <code data-fixed="">.frm</code>-Datei im Unterordner und die <code data-fixed="">.frx</code>-Datei im Stammordner. Der Import ist unzuverlässig; verzichte bei UserForms auf Ordnerannotationen. <code>edit --rubberduck-folders</code> exportiert zudem beim Start alle Module in Unterordnern erneut und überschreibt ihre Dateien. Hast du diese ohne laufende Sitzung geändert, führe zuerst <code>import --rubberduck-folders</code> aus.</p></div>
~~~
