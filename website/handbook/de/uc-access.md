# An einer Access-Datenbank arbeiten

~~~{raw} html
<p class="who">Deine Anwendung steckt in einer .accdb-Datei</p>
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

~~~{raw} html
<p>Access-Projekte bestehen hauptsächlich aus Code hinter Formularen und Berichten sowie aus Standard- und Klassenmodulen. All diesen Code kannst du exportieren, mit Git verwalten, durchsuchen und überprüfen.</p>
~~~

~~~{raw} html
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>access-vba export -f Orders.accdb --vba-directory src --in-file-headers</pre>
~~~

~~~{raw} html
<div class="tree"><span class="d">src\</span>
├── Form_Customers.cls     <span class="n">Code des Formulars «Customers»</span>
├── Form_OrderEntry.cls    <span class="n">Code des Formulars «OrderEntry»</span>
├── Report_Invoice.cls     <span class="n">Code des Berichts «Invoice»</span>
├── modPricing.bas
└── clsOrder.cls</div>
~~~

~~~{raw} html
<p>Standard- und Klassenmodule (<code data-fixed="">modPricing.bas</code>, <code data-fixed="">clsOrder.cls</code>) lassen sich mit <code data-fixed="">access-vba edit</code> bearbeiten oder importieren. Importiere und speichere keine <code data-fixed="">Form_…</code>- und <code data-fixed="">Report_…</code>-Dateien: In 0.5.1 können sie <a href="apps.html#apps-access">nur exportiert</a> werden; eine Rückübertragung erzeugt ein zusätzliches Klassenmodul, anstatt das Formular zu aktualisieren. Bearbeite den Code in Access und exportiere erneut. Bewahre die Datenbank an einem vertrauenswürdigen Ort auf. <code>export</code> schliesst Access nach dem Export.</p>
~~~
