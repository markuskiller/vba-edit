# references

<!-- setup -->

Ein VBA-Projekt kann auf externe Bibliotheken wie Microsoft Scripting Runtime oder ActiveX Data Objects verweisen, aber auch auf ein anderes Dokument oder ein Add-In. Die Verweise sind im Dokument gespeichert. Deshalb siehst du sie beim Code-Review nicht. Wenn du die Datei auf einen anderen Computer kopierst, funktionieren die Verweise dort unter Umständen nicht mehr. Mit diesem Befehl kannst du sie prüfen und übertragen.

~~~{raw} html
<div class="callout" data-only="access" hidden="">
<p class="callout-title">Für Access brauchst du eine neuere Version als 0.6.0a4</p>
<p>In 0.6.0a4 führen die Unterbefehle von <code data-fixed="">references</code> und die Option <code data-fixed="">--with-references</code> zu einem Abbruch mit der Meldung <em>Reference error</em>, wenn du <code data-fixed="">access-vba</code> verwendest. Das Problem ist <a href="versions.html#after-a4">nach 0.6.0a4 behoben</a>. Beachte, dass Access die Bibliothek seiner Datenbank-Engine (DAO) als <code data-fixed="">INSTALLED</code> statt als <code data-fixed="">DEFAULT</code> aufführt.</p>
</div>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Unterbefehl</th><th>Funktion</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">references list</code></td><td>Zeigt zu jedem Verweis den Namen, die Version, die GUID, den Pfad und die Beschreibung an.</td></tr>
<tr><td><code data-fixed="">references export</code></td><td>Schreibt die Verweise in eine TOML-Datei.</td></tr>
<tr><td><code data-fixed="">references import -r FILE</code></td><td>Fügt die Verweise aus einer TOML-Datei hinzu und überspringt bereits vorhandene Verweise. Mit <code data-fixed="">--sync</code> entfernt der Befehl zusätzlich alle Verweise, die in der Datei fehlen. Lässt sich ein Verweis nicht verarbeiten, endet der Befehl mit Exitcode 1. Die übrigen Verweise bleiben erhalten.</td></tr>
<tr><td><code data-fixed="">references validate</code></td><td>Meldet ungültige Verweise. Findet der Befehl mindestens einen, endet er mit Exitcode 1.</td></tr>
<tr><td><code data-fixed="">references add LIBRARY</code></td><td>Fügt über den Dateipfad einen einzelnen Verweis hinzu (<code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.dll</code>, <code data-fixed="">.olb</code>, …).</td></tr>
<tr><td><code data-fixed="">references remove NAME</code></td><td>Entfernt einen einzelnen Verweis anhand des Namens, den <code data-fixed="">list</code> anzeigt.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Wie bei den anderen Befehlen kannst du das Dokument mit <code data-fixed="">-f FILE</code> angeben. Ist es bereits geöffnet, verwendet vba-edit es direkt und lässt es offen. Bei <code data-fixed="">export</code> und <code data-fixed="">import</code> gibst du die TOML-Datei mit <code data-fixed="">-r FILE</code> (<code data-fixed="">--refs-file</code>) an. Standardmässig liegt sie unter dem Namen <code data-fixed="">&lt;document&gt;_refs.toml</code> im selben Ordner wie das Dokument.</p>
<p>Im aktiven Cloud-Dokument kannst du Verweise direkt auflisten, prüfen, hinzufügen und entfernen. Findet vba-edit die lokale Kopie nicht, gib beim Export und Import der Verweise den lokalen Pfad zur TOML-Datei mit <code data-fixed="">--refs-file</code> an.</p>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Schliesse in 0.6.0a4 zuerst das Dokument</p>
<p>Bis einschliesslich 0.6.0a4 schliesst ein <code data-fixed="">references</code>-Befehl mit <code data-fixed="">-f</code> am Ende das Dokument, ohne es zu speichern. Das gilt auch dann, wenn das Dokument bereits vor dem Aufruf geöffnet war und ungespeicherte Änderungen enthält. Speichere oder schliesse das Dokument, bevor du einen solchen Befehl ausführst. Das Problem ist <a href="versions.html#after-a4">nach 0.6.0a4 behoben</a>.</p>
</div>
~~~

~~~{raw} html
<div class="term" data-cast="references">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Verweise auflisten, filtern, exportieren und prüfen</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba references list -f Budget.xlsm
PS C:\Projects\budget&gt; excel-vba references list -f Budget.xlsm --no-default
PS C:\Projects\budget&gt; excel-vba references export -f Budget.xlsm -r budget-refs.toml --no-default
PS C:\Projects\budget&gt; excel-vba references validate -f Budget.xlsm</pre>
</div>
~~~

## Drei Arten von Verweisen

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Art</th><th>Bedeutung</th><th>Beispiele</th><th>Ausblenden mit</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">DEFAULT</code></td><td>In jedem neuen Dokument vorhanden.</td><td>VBA, die jeweilige Office-Anwendung, stdole, Office</td><td><code data-fixed="">--no-default</code></td></tr>
<tr><td><code data-fixed="">INSTALLED</code></td><td>Eine im System registrierte Bibliothek, die vba-edit anhand ihrer GUID erkennt.</td><td>Scripting Runtime, ADO</td><td><code data-fixed="">--no-installed</code></td></tr>
<tr><td><code data-fixed="">CUSTOM</code></td><td>Ein Verweis auf eine Datei, die vba-edit anhand ihres Pfads erkennt.</td><td>Deine eigene <code data-fixed="">.dotm</code>- oder <code data-fixed="">.xlam</code>-Datei</td><td><code data-fixed="">--no-custom</code></td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Bei <code data-fixed="">list</code> und <code data-fixed="">export</code> kannst du die drei Filter einzeln oder kombiniert verwenden.</p>
~~~

## Die TOML-Datei

~~~{raw} html
<p>Die exportierte TOML-Datei besteht aus reinem Text. Du kannst sie lesen, mit anderen Versionen vergleichen und bearbeiten. Die Tabelle <code data-fixed="">[metadata]</code> hält fest, wie die Datei entstanden ist. Jeder Verweis erhält einen eigenen Eintrag unter <code data-fixed="">[[references]]</code>.</p>
~~~

~~~{raw} html
<div class="codebox" data-label="shared-refs.toml">
<pre data-fixed=""><span class="c"># Registrierte Bibliothek, auf jedem Computer über die GUID auffindbar</span>
<span class="k">[[references]]</span>
name = <span class="s">"Scripting"</span>
guid = <span class="s">"{420B2830-E718-11CF-893D-00A0C9054228}"</span>
major = 1
minor = 0
description = <span class="s">"Microsoft Scripting Runtime"</span>

<span class="c"># Dateiverweis, über den Pfad auffindbar</span>
<span class="k">[[references]]</span>
name = <span class="s">"SharedMacros"</span>
path = <span class="s">'\\server\share\templates\SharedMacros.dotm'</span>
major = 0
minor = 0</pre>
</div>
~~~

## Verweise im Dokument mit der Datei abgleichen

~~~{raw} html
<p>Der Befehl <code data-fixed="">references import</code> allein fügt nur Verweise hinzu. Mit <code data-fixed="">--sync</code> entfernt er zusätzlich Verweise, die in der Datei fehlen.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references import -r shared-refs.toml --sync</pre>
~~~

~~~{raw} html
<p>Beim Abgleich bleiben Standardverweise erhalten und vba-edit lehnt gefilterte Exporte ab. Diese beiden Schutzmassnahmen kannst du mit <code data-fixed="">--force-overwrite</code> oder mit <code data-fixed="">force_overwrite = true</code> unter <code data-fixed="">[references]</code> ausschalten. Die gleichnamige Einstellung unter <code data-fixed="">[general]</code> gilt nur für den Export der Quelldateien.</p>
<p>Fehlt die Liste der Verweise, bricht der Abgleich ab. Eine Ausnahme sind leere Exporte mit den Metadaten von vba-edit. Für eine ausdrücklich leere Liste schreibst du <code data-fixed="">references = []</code> vor die erste Tabelle. Damit kannst du alle ungeschützten Verweise entfernen.</p>
<p>Der normale Import überspringt eine vorhandene GUID unabhängig von der Version. Der Abgleich prüft vor jeder Änderung die gesamte Liste. Bei einer abweichenden Version meldet er beide Versionen, behält die installierte Bibliothek, entfernt keine Verweise und endet mit Exitcode 1. Mit <code data-fixed="">--force-overwrite</code> fährt er nach der Warnung mit dem Entfernen fort. Scheitert das Hinzufügen eines Verweises, entfernt der Abgleich auch dann keine Verweise und endet mit Exitcode 1. Bereits hinzugefügte Verweise bleiben erhalten.</p>
~~~

(with-references)=
## Verweise zusammen mit dem Code übertragen

~~~{raw} html
<p>Mit <code data-fixed="">--with-references</code> verarbeiten die Befehle <code data-fixed="">export</code>, <code data-fixed="">import</code> und <code data-fixed="">edit</code> die Verweise im selben Durchgang wie den Code. Die Datei heisst dann immer <code data-fixed="">&lt;document&gt;_refs.toml</code> und liegt im VBA-Ordner.</p>
~~~

~~~{raw} html
<ul>
<li><code data-fixed="">export --with-references</code> schreibt zuerst den Code und danach die Datei mit den Verweisen.</li>
<li><code data-fixed="">import --with-references</code> stellt zuerst die Verweise wieder her und importiert dann den Code.</li>
<li><code data-fixed="">edit --with-references</code> schreibt die Datei beim Start und liest sie jedes Mal neu ein, wenn du sie speicherst. vba-edit übernimmt neu eingetragene Verweise ins Dokument und speichert es. Löschst du einen Eintrag aus der Datei, bleibt der Verweis im Dokument erhalten. Um ihn zu entfernen, verwende <code data-fixed="">references remove</code> oder <code data-fixed="">references import --sync</code>.</li>
</ul>
~~~

~~~{raw} html
<p>Lassen sich die Verweise nicht schreiben oder wiederherstellen, übertragen <code data-fixed="">export</code> und <code data-fixed="">import</code> den Code trotzdem und enden mit einem Exitcode ungleich 0.</p>
~~~

~~~{raw} html
<p class="muted">Bis einschliesslich 0.6.0a4 führt ein Fehler bei einem Verweis nur zu einer Warnung. Der Exitcode bleibt 0, auch bei <code data-fixed="">references import</code>. Während einer Sitzung neu hinzugefügte Verweise werden erst bei der nächsten Codeänderung gespeichert oder wenn du selbst speicherst. Beides hat sich <a href="versions.html#after-a4">nach 0.6.0a4</a> geändert.</p>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Verwende in 0.6.0a4 die separaten Befehle für Verweise</p>
<p>Bis einschliesslich 0.6.0a4 geben <code data-fixed="">export</code> und <code data-fixed="">import</code> mit <code data-fixed="">--with-references</code> lediglich <em>Could not export references</em> oder <em>Could not import references</em> aus. Die Verweise bleiben unverändert. Führe in diesen Versionen <code data-fixed="">references export -r FILE</code> und <code data-fixed="">references import -r FILE</code> jeweils als eigenen Schritt aus. Das Problem ist <a href="versions.html#after-a4">nach 0.6.0a4 behoben</a>.</p>
</div>
~~~
