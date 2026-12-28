# config-gen

<!-- setup -->

~~~{raw} html
<p>Mit dem Config Generator erstellst und bearbeitest du eine <a href="config.html">Konfigurationsdatei</a>, ohne TOML von Hand zu schreiben. Die Dateiauswahl zeigt die passenden Dateitypen für die jeweilige Office-Anwendung an. Nur bei Excel gibt es die <a href="apps.html#apps-excel">Option für xlwings</a>.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba config-gen</pre>
~~~

Der Config Generator gehört zur Standardinstallation. Falls Python Tkinter nicht findet, ändere die Python-Installation und aktiviere **Tcl/Tk und IDLE**. Die Windows-Programme enthalten Tk bereits.

(config-general)=
## General

~~~{raw} html
<p>Wähle Dokument, VBA-Ordner, <a href="headers.html">Header-Modus</a> und Zeichenkodierung. Mit <strong>Open Config…</strong> öffnest du eine bestehende Datei. Die <strong>TOML Preview</strong> aktualisiert sich bei jeder Änderung. Ziehe die Trennlinie nach oben, um mehr Zeilen zu sehen.</p>
<p>Trenne die <a href="filter.html">Muster für den Modulfilter</a> mit Leerzeichen oder Kommas. Enthält ein Muster selbst ein Leerzeichen oder Komma, setze es in doppelte Anführungszeichen. Im Beispiel erfasst <code data-fixed="">Vendor_*</code> Namen und <code data-fixed="">"Third Party/*"</code> Dateien im Ordner <code data-fixed="">Third Party</code> und seinen Unterordnern.</p>
~~~

~~~{raw} html
<figure>
<div class="shot"><button aria-label="Registerkarte General vergrössern" type="button"><img alt="Config Generator für Excel mit eingebetteten Headern, Metadaten, Rubberduck-Ordnern und zwei Ausschlussmustern" height="1349" loading="lazy" src="_static/img/config-gen.png" width="1200"/></button></div>
<figcaption>In diesem Excel-Projekt liegt der Quellordner dank <code data-fixed="">{file.path}\src</code> direkt neben <code data-fixed="">Budget.xlsm</code>.</figcaption>
</figure>
~~~

(config-references)=
## References

~~~{raw} html
<p>Wähle eine separate Datei für den <a href="references.html">Export und Import von Verweisen</a>. Die drei Filter gelten für <code data-fixed="">references list</code> und <code data-fixed="">references export</code>. Das Kontrollkästchen <strong>Include VBA references alongside code</strong> auf der Registerkarte <strong>General</strong> funktioniert unabhängig davon. Es verwendet die Datei <code data-fixed="">&lt;Dokument&gt;_refs.toml</code> im VBA-Ordner.</p>
<figure>
<div class="shot"><button aria-label="Registerkarte References vergrössern" type="button"><img alt="Registerkarte References mit ausgeschlossenen Standardverweisen und TOML-Vorschau für beide Registerkarten" height="920" loading="lazy" src="_static/img/config-gen-references.png" width="1200"/></button></div>
<figcaption>Hier schreibt <code data-fixed="">references export</code> die Datei <code data-fixed="">budget-refs.toml</code> neben die Arbeitsmappe und lässt die Standardverweise weg.</figcaption>
</figure>
~~~

(config-save)=
## Einstellungen speichern und wiederverwenden

~~~{raw} html
<p>Wähle <strong>Save Config…</strong> und speichere die Konfiguration als <code data-fixed="">vba-config.toml</code> im Projektordner. Mit den folgenden Befehlen startest du in diesem Ordner eine Bearbeitungssitzung oder exportierst die Verweise.</p>
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit --conf vba-config.toml</pre>
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references export --conf vba-config.toml</pre>
<p>Beim Öffnen und Speichern prüft der Generator die Konfiguration nach den <a href="config.html">Regeln der Kommandozeile</a>. Er behält gültige Einstellungen ohne eigenes Eingabefeld bei. Beim Speichern ersetzt er die bisherige Formatierung und die Kommentare. Der Fenstertitel und der erzeugte TOML-Kommentar zeigen die installierte Version an.</p>
~~~
