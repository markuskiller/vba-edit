# Konfigurationsdateien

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
<p>Wenn die Optionen für dein Projekt feststehen, speichere sie in einer TOML-Datei und gib diese mit <code data-fixed="">--conf</code> oder <code data-fixed="">--config</code> an. Dieselbe Datei kannst du für <code data-fixed="">edit</code>, <code data-fixed="">export</code>, <code data-fixed="">import</code> und <code data-fixed="">references</code> verwenden. Der <a href="config-gen.html">Konfigurationsgenerator</a> erstellt die Datei für dich.</p>
~~~

~~~{raw} html
<div class="callout warn"><p class="callout-title">Neue Konfigurationsdatei mit einem unkritischen Befehl testen</p><p>Kann die Konfigurationsdatei nicht gelesen werden, etwa weil sie fehlt oder ungültiges TOML enthält, gibt vba-edit <code data-fixed="">Error loading configuration file</code> aus und fährt mit den Standardeinstellungen fort. Dadurch kann es das aktive Dokument und den zugehörigen Ordner verwenden. Teste eine neue Datei zuerst mit <code>references list --conf FILE</code> und achte auf diese Meldung.</p></div>
~~~

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
file = <span class="s">"Budget.xlsm"</span>
vba_directory = <span class="s">"{file.name}-vba"</span>
in_file_headers = true
skip_empty = true</pre>
</div>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml</pre>
~~~

## Schlüssel

~~~{raw} html
<p>Als Schlüssel verwendest du den langen Optionsnamen ohne die beiden führenden Bindestriche. Ersetze die übrigen Bindestriche durch Unterstriche. Schalter nehmen die Werte <code data-fixed="">true</code> oder <code data-fixed="">false</code> an.</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>[general]</th><th>Wert</th><th>Entsprechung auf der Kommandozeile</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">file</code></td><td>Pfad</td><td><code data-fixed="">--file</code></td></tr>
<tr><td><code data-fixed="">vba_directory</code></td><td>Pfad, auch mit Platzhaltern</td><td><code data-fixed="">--vba-directory</code></td></tr>
<tr><td><code data-fixed="">in_file_headers</code>, <code data-fixed="">save_headers</code></td><td>Schalter (nur einen der beiden aktivieren)</td><td><a href="headers.html">Header-Optionen</a></td></tr>
<tr><td><code data-fixed="">save_metadata</code></td><td>Schalter</td><td><code data-fixed="">--save-metadata</code></td></tr>
<tr><td><code data-fixed="">rubberduck_folders</code></td><td>Schalter</td><td><code data-fixed="">--rubberduck-folders</code></td></tr>
<tr><td><code data-fixed="">encoding</code></td><td>Name, z. B. <code data-fixed="">"cp1252"</code></td><td><code data-fixed="">--encoding</code></td></tr>
<tr><td><code data-fixed="">detect_encoding</code></td><td>Schalter</td><td><code data-fixed="">--detect-encoding</code></td></tr>
<tr><td><code data-fixed="">with_references</code></td><td>Schalter</td><td><code data-fixed="">--with-references</code></td></tr>
<tr><td><code data-fixed="">skip_empty</code></td><td>Schalter</td><td><code data-fixed="">--skip-empty</code> (export, import)</td></tr>
<tr><td><code data-fixed="">keep_open</code>, <code data-fixed="">open_folder</code></td><td>Schalter</td><td><code data-fixed="">--keep-open</code> (export), <code data-fixed="">--open-folder</code></td></tr>
<tr><td><code data-fixed="">force_overwrite</code></td><td>Schalter</td><td><code data-fixed="">--force-overwrite</code></td></tr>
<tr><td><code data-fixed="">verbose</code>, <code data-fixed="">logfile</code></td><td>Schalter, Pfad</td><td><code data-fixed="">--verbose</code>, <code data-fixed="">--logfile</code></td></tr>
<tr><td><code data-fixed="">no_color</code></td><td>Schalter</td><td>Ohne Wirkung in dieser Version; verwende <code data-fixed="">--no-color</code></td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>[references]</th><th>Wert</th><th>Entsprechung auf der Kommandozeile</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">refs_file</code></td><td>Pfad</td><td><code data-fixed="">--refs-file</code> bei den <code data-fixed="">references</code>-Befehlen</td></tr>
<tr><td><code data-fixed="">no_default</code>, <code data-fixed="">no_installed</code>, <code data-fixed="">no_custom</code></td><td>Schalter</td><td>Filter für list und export</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Jeder Befehl ignoriert Schlüssel, die für ihn keine Bedeutung haben. So kannst du Einstellungen für den Export und die Bearbeitung in derselben Datei ablegen. Die Abschnitte <code data-fixed="">[office]</code>, <code data-fixed="">[excel]</code>, <code data-fixed="">[word]</code>, <code data-fixed="">[access]</code> und <code data-fixed="">[powerpoint]</code> sind für eine spätere Verwendung reserviert.</p>
~~~

(placeholders)=
## Platzhalter

~~~{raw} html
<p>Für <code data-fixed="">vba_directory</code> und <code data-fixed="">logfile</code> kannst du in der Konfigurationsdatei und auf der Kommandozeile Platzhalter verwenden. Für <code data-fixed="">file</code> sind keine Platzhalter zulässig.</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Platzhalter</th><th>Bedeutung</th><th>Beispiel für <code data-fixed="">C:\Projects\budget\Budget.xlsm</code></th></tr></thead>
<tbody>
<tr><td><code data-fixed="">{file.name}</code></td><td>Dokumentname ohne Dateiendung</td><td><code data-fixed="">Budget</code></td></tr>
<tr><td><code data-fixed="">{file.fullname}</code></td><td>Dokumentname mit Dateiendung</td><td><code data-fixed="">Budget.xlsm</code></td></tr>
<tr><td><code data-fixed="">{file.path}</code></td><td>Ordner des Dokuments</td><td><code data-fixed="">C:\Projects\budget</code></td></tr>
<tr><td><code data-fixed="">{file.vbaproject}</code></td><td>Name des VBA-Projekts (nur für den Ordner)</td><td><code data-fixed="">VBAProject</code></td></tr>
<tr><td><code data-fixed="">{config.path}</code></td><td>Ordner der Konfigurationsdatei</td><td></td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<pre data-fixed=""><span class="k">[general]</span>
file = <span class="s">"C:/Projects/budget/Budget.xlsm"</span>
vba_directory = <span class="s">"{file.path}/{file.name}-vba"</span>   <span class="c"># C:/Projects/budget/Budget-vba</span></pre>
~~~

~~~{raw} html
<p>Damit vba-edit die Platzhalter <code data-fixed="">{file.…}</code> auflösen kann, muss das Dokument bekannt sein. Gib es mit <code data-fixed="">file</code> oder <code data-fixed="">--file</code> an.</p>
~~~

## Pfade

~~~{raw} html
<ul><li>Relative Pfade für <code data-fixed="">file</code> und <code data-fixed="">vba_directory</code> beziehen sich auf den Ordner, in dem du den Befehl ausführst. Am einfachsten legst du die Konfigurationsdatei im Stammordner des Projekts ab und führst dort die Befehle aus.</li>
<li>Damit sich der VBA-Ordner unabhängig vom Arbeitsordner auf die Konfigurationsdatei bezieht, verwende <code data-fixed="">vba_directory = "{config.path}/src"</code>. In <code data-fixed="">file</code> sind in dieser Version keine Platzhalter möglich. Gib einen absoluten Dateipfad an, wenn Befehle aus verschiedenen Ordnern gestartet werden.</li>
<li>Bei einem relativen <code data-fixed="">file</code> wird <code data-fixed="">{file.path}</code> vom Ordner der Konfigurationsdatei aus berechnet, die Datei aber relativ zum Arbeitsordner geöffnet. Starte im Ordner der Konfigurationsdatei oder verwende einen absoluten Dateipfad, wenn du <code data-fixed="">{file.path}</code> nutzt.</li>
<li>In TOML-Zeichenketten mit doppelten Anführungszeichen dient der umgekehrte Schrägstrich als Escape-Zeichen. Verwende normale Schrägstriche, verdopple die umgekehrten Schrägstriche oder nutze einfache Anführungszeichen wie bei <code data-fixed="">'C:\Projects\budget'</code>.</li></ul>
~~~

## Die Kommandozeile hat Vorrang

~~~{raw} html
<p>Was du auf der Kommandozeile angibst, überschreibt für diesen Aufruf die entsprechenden Einstellungen in der Datei. So kannst du auch den Header-Modus wechseln.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml --vba-directory build/vba   <span class="c"># nur dieses Mal einen anderen Ordner verwenden</span>
<span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml --save-headers             <span class="c"># obwohl in der Datei in_file_headers steht</span></pre>
~~~
