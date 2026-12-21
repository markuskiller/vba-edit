# An einer Access-Datenbank arbeiten

~~~{raw} html
<p class="who">Deine Anwendung steckt in einer .accdb-Datei</p>
~~~

<!-- setup -->

Der VBA-Code eines Access-Projekts steckt meist in Formularen und Berichten sowie in einigen Standard- und Klassenmodulen. Diesen gesamten Code kannst du in Dateien exportieren.

~~~{raw} html
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>access-vba edit -f Orders.accdb --vba-directory src</pre>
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
<ul>
<li>Wenn du <code data-fixed="">Form_OrderEntry.cls</code> speicherst, aktualisiert vba-edit den Code direkt im Formular <span class="badge new">0.6</span>. Das Layout gestaltest du weiterhin in Access.</li>
<li>Bevor du die Codedatei eines neuen Formulars importieren kannst, musst du das Formular in Access anlegen und die Eigenschaft <em>Has Module</em> auf «Ja» setzen.</li>
<li>Bewahre die Datenbank an einem vertrauenswürdigen Speicherort auf und schliesse sie nach der Sitzung selbst.</li>
</ul>
~~~
