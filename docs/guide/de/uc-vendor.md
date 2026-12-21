# Fremden Code von der Bearbeitung ausschliessen

~~~{raw} html
<div class="vba-marks"><span class="badge new">0.6</span></div>
~~~

~~~{raw} html
<p class="who">Dein Projekt enthält Code von Dritten</p>
~~~

Viele Arbeitsmappen enthalten Module von Drittanbietern, automatisch erzeugten Code oder ein Formular, an das sich niemand herantraut. Schliesse diese Komponenten einmal in der Konfiguration aus. Dann kann kein Befehl sie exportieren, überschreiben oder löschen.

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
file = <span class="s">"Budget.xlsm"</span>
vba_directory = <span class="s">"src"</span>
in_file_headers = true
exclude = [<span class="s">"Vendor_*"</span>, <span class="s">"JsonConverter"</span>, <span class="s">"LockedForm.frm"</span>]</pre>
</div>
~~~

~~~{raw} html
<p>Verwendest du Rubberduck-Ordner? <a href="versions.html#upgrade-filter">Schliesse den Ordner des Drittanbieters ausdrücklich aus</a>, damit der Ausschluss für alle Modulnamen gilt.</p>
<p>Du kannst die Auswahl auch umkehren. Wenn du in einem grossen Projekt nur wenige Module betreust, liste sie unter <code data-fixed="">include</code> auf. Alle übrigen Module bleiben unberührt.</p>
~~~
