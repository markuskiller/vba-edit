# config-gen

<!-- setup -->

~~~{raw} html
<p>Öffnet den Config Generator. In diesem kleinen Fenster erstellst du eine <a href="config.html">Konfigurationsdatei</a>, ohne TOML von Hand zu schreiben. Der Config Generator gehört zur Standardinstallation.</p>
<p>Bei einer Python-Installation verwendet der Generator Tkinter. Falls es fehlt, ändere die Python-Installation und aktiviere Tcl/Tk und IDLE. Die Windows-Programme enthalten Tk bereits.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba config-gen</pre>
~~~

~~~{raw} html
<figure>
<div class="shot"><button aria-label="Screenshot vergrössern" type="button"><img alt="Config Generator für Excel mit Dateipfaden, Header-Modus, Zeichenkodierung, Verhaltensoptionen und Modulfiltern über der TOML-Vorschau" height="1338" loading="lazy" src="_static/img/config-gen.png" width="1200"/></button></div>
<figcaption><b>Screenshot.</b> Der mit <code data-fixed="">excel-vba config-gen</code> gestartete Config Generator zeigt eine geladene Beispielkonfiguration. Im unteren Bereich siehst du, welchen TOML-Text der Generator speichert.</figcaption>
</figure>
~~~

~~~{raw} html
<ul>
<li>Auf der Registerkarte <strong>General</strong> wählst du Dokument, Ordner, Header-Modus und Zeichenkodierung aus. Hier kannst du auch die übrigen Optionen ein- und ausschalten und Muster für den Ein- und Ausschluss von Modulen eingeben.</li>
<li>Auf der Registerkarte <strong>References</strong> wählst du die Datei für die Verweise und die zugehörigen Filter aus.</li>
<li>Die Vorschau unter <strong>TOML Preview</strong> aktualisiert sich bei jeder Änderung. Mit <strong>Open Config…</strong> lädst du eine vorhandene Datei ins Formular. Mit <strong>Save Config…</strong> speicherst du die Konfiguration.</li>
</ul>
~~~

Jedes Werkzeug öffnet den Generator für die zugehörige Anwendung. So zeigt die Dateiauswahl die passenden Dateitypen an. Für Excel gibt es zusätzlich ein Kontrollkästchen für xlwings.
