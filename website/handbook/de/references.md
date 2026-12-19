# references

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

Ein VBA-Projekt kann auf externe Bibliotheken wie Microsoft Scripting Runtime oder ActiveX Data Objects verweisen, aber auch auf ein anderes Dokument oder ein Add-In. Die Verweise sind im Dokument gespeichert. Deshalb siehst du sie beim Code-Review nicht. Wenn du die Datei auf einen anderen Computer kopierst, funktionieren die Verweise dort unter Umständen nicht mehr. Mit diesem Befehl kannst du sie prüfen und übertragen.

~~~{raw} html
<div class="callout warn"><p class="callout-title">Nicht mit Access in 0.5.1</p><p>Bei <code data-fixed="">access-vba</code> enden alle Unterbefehle von <code>references</code> sowie <code data-fixed="">--with-references</code> mit <code data-fixed="">Document object does not support VBA projects</code>.</p></div>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Unterbefehl</th><th>Funktion</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">references list</code></td><td>Zeigt zu jedem Verweis den Namen, die Version, die GUID, den Pfad und die Beschreibung an.</td></tr>
<tr><td><code data-fixed="">references export</code></td><td>Schreibt die Verweise in eine TOML-Datei.</td></tr>
<tr><td><code data-fixed="">references import -r FILE</code></td><td>Fügt die Verweise aus einer TOML-Datei hinzu und überspringt bereits vorhandene Verweise. Mit <code data-fixed="">--sync</code> entfernt der Befehl zusätzlich alle Verweise, die in der Datei fehlen. Kann ein Verweis nicht hinzugefügt werden, erscheint eine Warnung; der Exitcode bleibt 0.</td></tr>
<tr><td><code data-fixed="">references validate</code></td><td>Meldet ungültige Verweise. Findet der Befehl mindestens einen, endet er mit Exitcode 1.</td></tr>
<tr><td><code data-fixed="">references add LIBRARY</code></td><td>Fügt über den Dateipfad einen einzelnen Verweis hinzu (<code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.dll</code>, <code data-fixed="">.olb</code>, …).</td></tr>
<tr><td><code data-fixed="">references remove NAME</code></td><td>Entfernt einen einzelnen Verweis anhand des Namens, den <code data-fixed="">list</code> anzeigt.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Wie bei den anderen Befehlen kannst du das Dokument mit <code data-fixed="">-f FILE</code> angeben. Bei <code data-fixed="">export</code> und <code data-fixed="">import</code> gibst du die TOML-Datei mit <code data-fixed="">-r FILE</code> (<code data-fixed="">--refs-file</code>) an. Standardmässig liegt sie unter dem Namen <code data-fixed="">&lt;document&gt;_refs.toml</code> im selben Ordner wie das Dokument.</p>
~~~

~~~{raw} html
<div class="callout warn"><p class="callout-title">Dokument zuerst speichern</p><p>Ein <code>references</code>-Befehl mit <code data-fixed="">-f</code> schliesst das Dokument anschliessend ohne zu speichern, auch wenn es bereits geöffnet war und ungespeicherte Änderungen hatte. Speichere oder schliesse das Dokument zuerst.</p></div>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references list -f Budget.xlsm
<span class="p">PS&gt; </span>excel-vba references list -f Budget.xlsm --no-default                       <span class="c"># only what you added</span>
<span class="p">PS&gt; </span>excel-vba references export -f Budget.xlsm -r budget-refs.toml --no-default
<span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm</pre>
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
<p>Solange du <code data-fixed="">--force-overwrite</code> weglässt, greifen zwei Schutzmassnahmen. vba-edit entfernt keine Standardverweise und lehnt Dateien ab, die du mit Filtern exportiert hast. Sonst würde der Abgleich genau die Verweise entfernen, die du beim Export bewusst weggelassen hast.</p>
~~~

(with-references)=
## Verweise zusammen mit dem Code übertragen

~~~{raw} html
<p><code data-fixed="">--with-references</code> soll die Verweise gleichzeitig mit dem Code in einer Datei namens <code data-fixed="">&lt;document&gt;_refs.toml</code> im VBA-Ordner verarbeiten. In 0.5.1 funktioniert dies nur mit <code>edit</code>.</p>
~~~

~~~{raw} html
<ul><li><code>edit --with-references</code> schreibt die Datei beim Start und liest sie beim Speichern neu ein. Neue Verweise werden dem Dokument hinzugefügt. Das Dokument wird dabei nicht sofort gespeichert, sondern erst bei der nächsten synchronisierten Codeänderung oder wenn du es selbst speicherst. Löschst du einen Eintrag aus der Datei, bleibt der Verweis im Dokument erhalten. Verwende <code>references remove</code> oder <code>references import --sync</code>, um ihn zu entfernen.</li><li><code>export --with-references</code> und <code>import --with-references</code> übertragen den Code, melden dann <code data-fixed="">Could not export references</code> oder <code data-fixed="">Could not import references</code> und lassen die Verweise unverändert. Der Exitcode ist 0.</li></ul>
~~~

~~~{raw} html
<p>Führe bei <code>export</code> und <code>import</code> die Verweisbefehle deshalb separat aus:</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references export -f Budget.xlsm -r src/Budget_refs.toml
<span class="p">PS&gt; </span>excel-vba references import -f Budget.xlsm -r src/Budget_refs.toml</pre>
~~~
