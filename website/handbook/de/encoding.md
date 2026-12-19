# Zeichenkodierung

~~~{raw} html
<p>Beim Austausch von VBA-Code sind zwei Zeichenkodierungen im Spiel. Der VBA-Editor unterstützt kein Unicode. Er liest und schreibt Code mit der Windows-Codepage deines Systems. Auf westeuropäischen und US-amerikanischen Systemen ist das <code data-fixed="">cp1252</code>. Deine Dateien verwenden standardmässig dieselbe Codepage. Wählst du für die Dateien eine andere Kodierung, wandelt vba-edit den Code zwischen den beiden Kodierungen um.</p>
~~~

~~~{raw} html
<dl class="opts">
<div><dt>--encoding ENC <small>-e</small></dt><dd>Legt die Kodierung der Dateien im VBA-Ordner fest, zum Beispiel <code data-fixed="">utf-8</code>. Beim Export wandelt vba-edit den Code von der Windows-Codepage in diese Kodierung um, beim Import wieder zurück.</dd></div>
<div><dt>--detect-encoding <small>-d</small></dt><dd>Ermittelt die Kodierung für jede Datei einzeln. Ist eine Bytereihenfolge-Markierung (BOM) vorhanden, gibt sie die Kodierung vor. Andernfalls liest vba-edit gültigen UTF-8-Text als UTF-8 und alles andere mit der Windows-Codepage. Beim Export behalten bestehende Dateien ihre Kodierung. Für neue Dateien gilt die Windows-Codepage. Die Option lässt sich weder mit <code data-fixed="">--encoding</code> noch mit <code data-fixed="">--bidirectional</code> kombinieren.</dd></div>
</dl>
~~~

~~~{raw} html
<p>Für die meisten Projekte eignet sich die Standardeinstellung. <a href="editor-setup.html">Stelle deinen Editor auf dieselbe Codepage ein</a>. Welche Kodierung du auch wählst, verwende sie für alle Befehle, die auf diesen Ordner zugreifen.</p>
~~~

Eine Einschränkung gilt bei jeder Dateikodierung. Der VBA-Editor kann nur Zeichen speichern, die sich in der Windows-Codepage darstellen lassen. Auf einem westeuropäischen System betrifft diese Einschränkung zum Beispiel japanische Schriftzeichen. Muss vba-edit ein Klassenmodul oder eine UserForm mit einem solchen Zeichen vollständig importieren, bricht es den Import ab und nennt das problematische Zeichen. So bleibt der Code unbeschädigt.

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Bleib bis einschliesslich 0.6.0a4 bei der Windows-Codepage</p>
<p>Bis einschliesslich 0.6.0a4 führt <code data-fixed="">--encoding</code> keine Umwandlung durch. vba-edit liest den exportierten Code in der angegebenen Kodierung ein, obwohl Office ihn mit der Windows-Codepage geschrieben hat. Mit <code data-fixed="">utf-8</code> kann der Export eines Moduls mit Umlauten oder Akzenten deshalb fehlschlagen oder fehlerhafte Zeichen liefern. Auch <code data-fixed="">--detect-encoding</code> erkennt in diesen Versionen keine Kodierung und liest jede Datei mit der Standardkodierung des Systems. Verwende bei diesen Versionen die Standardkodierung. Beide Optionen funktionieren <a href="versions.html#after-a4">nach 0.6.0a4</a> wie hier beschrieben.</p>
</div>
~~~
