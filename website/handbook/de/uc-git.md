# VBA-Code mit Git versionieren

~~~{raw} html
<p class="who">Du betreust eine wichtige <span data-app-noun="">Excel-Datei</span></p>
~~~

<!-- setup -->

~~~{raw} html
<p>«Was hat sich seit letztem Monat geändert?» Wenn du deinen VBA-Code mit Git versionierst, genügt zur Antwort ein <code data-fixed="">git diff</code>.</p>
~~~

~~~{raw} html
<ol>
<li>Exportiere den Code mit vollständigen Headern, damit jede Datei ein ganzes Modul enthält. Halte diesen Ausgangsstand in einem ersten Commit fest.</li>
<li>Lass <code data-fixed="">edit</code> während der Arbeit laufen. Erstelle nach jeder abgeschlossenen Änderung einen Commit.</li>
<li>Hast du auch im VBA-Editor Code geändert? Führe vor dem Commit <code data-fixed="">export</code> aus, damit die Dateien auch diese Änderungen enthalten.</li>
</ol>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers
<span class="p">PS&gt; </span>git init -b main
<span class="p">PS&gt; </span>git add src
<span class="p">PS&gt; </span>git commit -m "Baseline export of Budget.xlsm"</pre>
~~~

~~~{raw} html
<div class="term" data-cast="git">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Ausgangsstand, Tagesarbeit und der Vergleich mit Git</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; git status --short
PS C:\Projects\budget&gt; git diff src/Helpers.bas</pre>
</div>
~~~

~~~{raw} html
<p>Für ein solches Repository bietet sich die folgende <code data-fixed="">.gitignore</code> an.</p>
~~~

~~~{raw} html
<div class="codebox" data-label=".gitignore">
<pre data-copy="" data-fixed="">.vba-edit/        <span class="c"># Status bidirektionaler Sitzungen</span>
vba_edit.log*     <span class="c"># Protokolldateien</span>
~$*               <span class="c"># Sperrdateien von Office</span></pre>
</div>
~~~

~~~{raw} html
<p>Nimm die <code data-fixed="">.frx</code>-Dateien deiner UserForms unbedingt ins Repository auf. Ohne diese Binärdateien lassen sich die Formulare nicht wiederherstellen. Ob du auch die Office-Datei selbst versionierst, entscheidest du. Nur sie enthält alles, einschliesslich der Tabellenblätter, Daten und Formulare. Sie ist allerdings eine Binärdatei und ändert sich bei jedem Speichern.</p>
~~~

Der VBA-Editor erwartet Windows-Zeilenenden. Lege deshalb in Git fest, dass die VBA-Dateien im Arbeitsverzeichnis diese Zeilenenden behalten.

~~~{raw} html
<div class="codebox" data-label=".gitattributes">
<pre data-copy="" data-fixed="">*.bas  text eol=crlf working-tree-encoding=CP1252
*.cls  text eol=crlf working-tree-encoding=CP1252
*.frm  text eol=crlf working-tree-encoding=CP1252
*.frx  binary</pre>
</div>
~~~

~~~{raw} html
<p class="muted">Die Angabe <code data-fixed="">working-tree-encoding</code> ist optional. Damit speichert Git die Dateien intern als UTF-8. So zeigen auch die Vergleichsansichten auf Hosting-Plattformen Sonderzeichen korrekt an.</p>
~~~
