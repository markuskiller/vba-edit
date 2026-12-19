# config-gen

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
<p>Öffnet den Config Generator. In diesem kleinen Fenster erstellst du eine <a href="config.html">Konfigurationsdatei</a>, ohne TOML von Hand zu schreiben. Der Config Generator gehört zur Standardinstallation.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba config-gen</pre>
~~~

~~~{raw} html
<ul>
<li>Auf der Registerkarte <strong>General</strong> wählst du Dokument, Ordner, Header-Modus und Zeichenkodierung aus. Hier kannst du auch die übrigen Optionen ein- und ausschalten.</li>
<li>Auf der Registerkarte <strong>References</strong> wählst du die Datei für die Verweise und die zugehörigen Filter aus.</li>
<li>Die Vorschau unter <strong>TOML Preview</strong> aktualisiert sich bei jeder Änderung. Mit <strong>Open Config…</strong> lädst du eine vorhandene Datei ins Formular. Mit <strong>Save Config…</strong> speicherst du die Konfiguration.</li>
</ul>
~~~

Jedes Werkzeug öffnet den Generator für die zugehörige Anwendung. So zeigt die Dateiauswahl die passenden Dateitypen an. Für Excel gibt es zusätzlich einen Schalter für xlwings.
