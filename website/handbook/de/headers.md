# Header und UserForms

~~~{raw} html
<p>Jedes VBA-Modul hat einen Header, den der VBA-Editor ausblendet. Er enthält eine Versionszeile, manchmal einen <code data-fixed="">BEGIN … END</code>-Block und Zeilen mit <code data-fixed="">Attribute VB_…</code>. Bei einem Standardmodul steht wenig im Header. Bei einer Klasse enthält er Einstellungen wie <code data-fixed="">VB_PredeclaredId</code>, bei einer UserForm die Verknüpfung mit ihrem Layout. Du bestimmst, wie vba-edit den Header speichert.</p>
~~~

| Option | Inhalt der Codedatei | Speicherort des Headers | Geeignet für |
| --- | --- | --- | --- |
| keine (Standard) | nur Code | wird nicht gespeichert | Standardmodule und einfache Klassen |
| `--in-file-headers` | Header und Code | in derselben Datei | Komplette Module, Git, Klassenattribute und UserForms |
| `--save-headers` | nur Code | `Name.header` | Momentaufnahmen zum Lesen und Vergleichen. Import und edit lesen diese Dateien in 0.5.1 nicht. |

~~~{raw} html
<p>Die beiden Optionen schliessen sich gegenseitig aus. So sieht die Datei eines Klassenmoduls mit <code data-fixed="">--in-file-headers</code> aus.</p>
~~~

~~~{raw} html
<div class="codebox" data-label="src\Invoice.cls">
<pre data-fixed="">VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Invoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
<span class="k">Option Explicit</span></pre>
</div>
~~~

## UserForms: `--in-file-headers` verwenden

~~~{raw} html
<p>Ohne Header lässt sich eine UserForm nicht wiederherstellen. Enthält dein Projekt UserForms und gibst du keine Header-Option an, brechen <code data-fixed="">export</code> und <code data-fixed="">edit</code> ab. Die Fehlermeldung fordert dich auf, <code data-fixed="">--in-file-headers</code> oder <code data-fixed="">--save-headers</code> anzugeben.</p>
~~~

~~~{raw} html
<div class="callout warn"><p class="callout-title">`--save-headers` ist bei UserForms nur für den Export geeignet</p><p>Beide Optionen erlauben den Export, aber nur <code data-fixed="">--in-file-headers</code> erzeugt eine <code data-fixed="">.frm</code>-Datei, die sich erneut importieren lässt. Beim Import oder Speichern einer mit <code data-fixed="">--save-headers</code> exportierten UserForm wird sie durch ein leeres Formular ersetzt.</p></div>
~~~

~~~{raw} html
<ul>
<li>Bearbeite den Code in der <code data-fixed="">.frm</code>-Datei. Lass die <code data-fixed="">.frx</code>-Datei unverändert. Sie enthält Binärdaten und ist durch vba-edit schreibgeschützt. Ist sie beschädigt, funktioniert die UserForm nicht mehr.</li>
<li>Gestalte das Layout der UserForm im VBA-Editor. Führe danach erneut <code data-fixed="">export</code> aus, um das Layout in die Dateien zu übernehmen.</li>
</ul>
~~~

~~~{raw} html
<p>Access kennt keine UserForms. Access-Formulare sind ein eigener Objekttyp. vba-edit <a href="apps.html#apps-access">exportiert nur ihren Code</a>.</p>
~~~

## Header-Modus wechseln

~~~{raw} html
<p>Du kannst den Modus wechseln. In <code data-fixed="">vba_metadata.json</code> liest vba-edit nach, welchen Header-Modus du beim letzten Export verwendet hast. Hat sich der Modus geändert, exportiert vba-edit die Module erneut und entfernt überflüssige <code data-fixed="">.header</code>-Dateien.</p>
~~~
