# Rubberduck-Ordner

<!-- setup -->

~~~{raw} html
<p>Der VBA-Editor zeigt alle Module in einer flachen Liste an. Mit dem Add-in <a href="https://rubberduckvba.com/">Rubberduck</a> hat sich eine Konvention zur Gliederung der Module etabliert. Ein Kommentar am Anfang des Moduls gibt den Ordner an.</p>
~~~

~~~{raw} html
<pre data-fixed=""><span class="c">'@Folder("Domain.Billing")</span>
<span class="k">Option Explicit</span></pre>
~~~

~~~{raw} html
<p>Mit <code data-fixed="">--rubberduck-folders</code> legt vba-edit die entsprechenden Verzeichnisse an. Punkte trennen die Ordnerebenen. Das Modul aus dem Beispiel landet also im Unterordner <code data-fixed="">Domain\Billing\</code> deines VBA-Ordners. Module ohne Ordnerangabe bleiben direkt im VBA-Ordner. Du brauchst Rubberduck dafür nicht zu installieren.</p>
<p>Bei <em>Unsafe @Folder annotation</em> oder <em>@Folder resolves outside the VBA directory</em> verwende einen relativen Ordnernamen wie <code data-fixed="">Domain.Billing</code>. Prüfe, ob der Pfad absolut ist, auf einen übergeordneten Ordner verweist oder umgeleitet wird. Bei <em>Unsafe component name</em> gib dem Modul in Office einen unter Windows gültigen Dateinamen. Der Export überspringt das betroffene Modul und endet nach den übrigen Modulen mit Exitcode 1.</p>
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
<ul>
<li>Schreibe <code data-fixed="">'@Folder("A.B")</code> oder <code data-fixed="">'@Folder "A.B"</code> in die Kommentarzeilen am Anfang des Moduls. Gross- und Kleinschreibung spielen keine Rolle. Der Name muss in Anführungszeichen stehen.</li>
<li>Die Zuordnung funktioniert in beide Richtungen. Liegt eine Datei in einem Unterordner, schreiben <code data-fixed="">import</code> und <code data-fixed="">edit</code> die passende Ordnerangabe ins Modul und ersetzen dabei eine abweichende Angabe. Um ein Modul zu verschieben, verschiebst du also einfach seine Datei. Deren Inhalt bleibt zunächst unverändert. Erst beim nächsten <code data-fixed="">export</code> gelangt die neue Ordnerangabe in die Datei.</li>
<li class="muted">Bis einschliesslich 0.6.0a4 gilt beim Import einer UserForm, einer neuen Klasse oder einer Klasse mit geändertem Header die Ordnerangabe in der Datei, auch wenn die Datei in einem anderen Ordner liegt. Dieses Verhalten wurde <a href="versions.html#after-a4">nach 0.6.0a4</a> korrigiert.</li>
<li>Bei einer UserForm kommt die <code data-fixed="">.frx</code>-Datei zusammen mit der <code data-fixed="">.frm</code>-Datei in denselben Ordner.</li>
<li>Verwende die Option durchgehend. Hast du einen Ordner damit exportiert, gib sie auch beim Importieren und Bearbeiten an. Nur so durchsucht vba-edit auch die Unterordner.</li>
</ul>
~~~
