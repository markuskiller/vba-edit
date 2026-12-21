# Konfigurationsdateien

<!-- setup -->

~~~{raw} html
<p>Wenn die Optionen für dein Projekt feststehen, speichere sie in einer TOML-Datei und gib diese mit <code data-fixed="">--conf</code> oder <code data-fixed="">--config</code> an. Dieselbe Datei kannst du für <code data-fixed="">edit</code>, <code data-fixed="">export</code>, <code data-fixed="">import</code> und <code data-fixed="">references</code> verwenden. Der <a href="config-gen.html">Konfigurationsgenerator</a> erstellt die Datei für dich.</p>
~~~

Fehlt die Konfigurationsdatei oder enthält sie ungültiges TOML, bricht der Befehl ab, bevor er auf ein Dokument zugreift. Die Meldung nennt die Ursache und bei einem Syntaxfehler auch die betroffene Zeile.

~~~{raw} html
<p class="muted">Bis einschliesslich 0.6.0a4 meldet der Befehl den Fehler und fährt dann mit den Standardeinstellungen fort. Dadurch kann er das aktive Dokument und dessen Ordner verwenden. Teste eine neue Konfigurationsdatei bei diesen Versionen zuerst mit einem unkritischen Befehl wie <code data-fixed="">references list --conf FILE</code>. Der Fehler wurde <a href="versions.html#after-a4">nach 0.6.0a4</a> behoben.</p>
~~~

~~~{raw} html
<div class="term" data-cast="config">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Eine Konfigurationsdatei im Einsatz</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; Get-Content vba-config.toml
PS C:\Projects\budget&gt; excel-vba export --conf vba-config.toml</pre>
</div>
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
<tr><td><code data-fixed="">include</code>, <code data-fixed="">exclude</code></td><td>Liste von Mustern</td><td><a href="filter.html">Modulfilter</a></td></tr>
<tr><td><code data-fixed="">encoding</code></td><td>Name, z. B. <code data-fixed="">"cp1252"</code></td><td><code data-fixed="">--encoding</code></td></tr>
<tr><td><code data-fixed="">detect_encoding</code></td><td>Schalter</td><td><code data-fixed="">--detect-encoding</code></td></tr>
<tr><td><code data-fixed="">with_references</code></td><td>Schalter</td><td><code data-fixed="">--with-references</code></td></tr>
<tr><td><code data-fixed="">bidirectional</code></td><td>Schalter</td><td><code data-fixed="">--bidirectional</code> (edit)</td></tr>
<tr><td><code data-fixed="">xlwings</code></td><td>Schalter</td><td><code data-fixed="">--xlwings</code> (Excel mit Python)</td></tr>
<tr><td><code data-fixed="">skip_empty</code></td><td>Schalter</td><td><code data-fixed="">--skip-empty</code> (export, import)</td></tr>
<tr><td><code data-fixed="">keep_open</code>, <code data-fixed="">open_folder</code></td><td>Schalter</td><td><code data-fixed="">--keep-open</code> (export), <code data-fixed="">--open-folder</code></td></tr>
<tr><td><code data-fixed="">force_overwrite</code></td><td>Schalter</td><td><code data-fixed="">--force-overwrite</code></td></tr>
<tr><td><code data-fixed="">verbose</code>, <code data-fixed="">logfile</code></td><td>Schalter, Pfad</td><td><code data-fixed="">--verbose</code>, <code data-fixed="">--logfile</code></td></tr>
<tr><td><code data-fixed="">no_color</code></td><td>Schalter</td><td><code data-fixed="">--no-color</code></td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>[references]</th><th>Wert</th><th>Entsprechung auf der Kommandozeile</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">refs_file</code></td><td>Pfad</td><td><code data-fixed="">--refs-file</code> bei den <code data-fixed="">references</code>-Befehlen</td></tr>
<tr><td><code data-fixed="">force_overwrite</code></td><td>Schalter</td><td><code data-fixed="">--force-overwrite</code> nur beim Abgleich der Verweise</td></tr>
<tr><td><code data-fixed="">no_default</code>, <code data-fixed="">no_installed</code>, <code data-fixed="">no_custom</code></td><td>Schalter</td><td>Filter für list und export</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Trage die Optionen unter <code data-fixed="">[general]</code> oder <code data-fixed="">[references]</code> ein. Bei einer leeren Datei, Optionen ausserhalb einer Tabelle, unbekannten Tabellen oder Schlüsseln und falschen Werttypen bricht der Befehl ab, bevor er ein Dokument öffnet. Schreibe die Werte für Schalter ohne Anführungszeichen. Du kannst gültige Optionen für mehrere Befehle in derselben Datei ablegen. Jeder Befehl verwendet nur die für ihn passenden Optionen.</p>
<p>Die Tabellen <code data-fixed="">[office]</code>, <code data-fixed="">[excel]</code>, <code data-fixed="">[word]</code>, <code data-fixed="">[access]</code>, <code data-fixed="">[powerpoint]</code> und <code data-fixed="">[advanced]</code> sind für eine spätere Verwendung reserviert.</p>
~~~

~~~{raw} html
<div class="callout">
<p class="callout-title">Farben in 0.6.0a4</p>
<p>Bis einschliesslich 0.6.0a4 ignoriert vba-edit den Schlüssel <code data-fixed="">no_color</code>. Gib bei diesen Versionen auf der Kommandozeile <code data-fixed="">--no-color</code> an oder setze die Umgebungsvariable <code data-fixed="">NO_COLOR</code>. Der Schlüssel funktioniert in den Versionen <a href="versions.html#after-a4">nach 0.6.0a4</a>.</p>
</div>
~~~

(placeholders)=
## Platzhalter

~~~{raw} html
<p>Für <code data-fixed="">vba_directory</code>, <code data-fixed="">refs_file</code> und <code data-fixed="">logfile</code> kannst du sowohl in der Konfigurationsdatei als auch auf der Kommandozeile Platzhalter verwenden. Für <code data-fixed="">file</code> ist nur <code data-fixed="">{config.path}</code> zulässig.</p>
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
<p>Die Platzhalter <code data-fixed="">{file.…}</code> beziehen sich auf das Dokument, das du mit <code data-fixed="">--file</code> oder <code data-fixed="">file</code> angibst. Ohne diese Angabe verwendet vba-edit das aktive Dokument. <code data-fixed="">{file.vbaproject}</code> ist nur im Pfad zum VBA-Ordner zulässig.</p>
~~~

## Pfade

~~~{raw} html
<ul>
<li>Relative Pfade für <code data-fixed="">file</code> oder <code data-fixed="">vba_directory</code> beziehen sich auf den Ordner, in dem du den Befehl ausführst. Der Speicherort der Konfigurationsdatei spielt dabei keine Rolle. Am einfachsten legst du die Konfigurationsdatei im Stammordner des Projekts ab und führst dort die Befehle aus.</li>
<li>Soll sich ein Pfad unabhängig vom Arbeitsordner auf den Speicherort der Konfigurationsdatei beziehen, beginne ihn mit <code data-fixed="">{config.path}</code>. Beispiele dafür sind <code data-fixed="">file = "{config.path}/Budget.xlsm"</code> und <code data-fixed="">vba_directory = "{config.path}/src"</code>. Für <code data-fixed="">file</code> brauchst du dazu eine Version <a href="versions.html#after-a4">nach 0.6.0a4</a>.</li>
<li>In TOML-Zeichenketten mit doppelten Anführungszeichen dient der umgekehrte Schrägstrich als Escape-Zeichen. Verwende bei Windows-Pfaden normale Schrägstriche, verdopple die umgekehrten Schrägstriche oder setze den Pfad in einfache Anführungszeichen wie bei <code data-fixed="">'C:\Projects\budget'</code>.</li>
</ul>
~~~

## Die Kommandozeile hat Vorrang

Was du auf der Kommandozeile angibst, überschreibt für diesen Aufruf die entsprechenden Einstellungen in der Datei. So kannst du den Header-Modus wechseln. Eine Liste von Mustern auf der Kommandozeile ersetzt die entsprechende Liste in der Datei vollständig.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml --vba-directory build/vba   <span class="c"># nur dieses Mal einen anderen Ordner verwenden</span>
<span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml --save-headers             <span class="c"># obwohl in der Datei in_file_headers steht</span></pre>
~~~
