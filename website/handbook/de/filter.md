# Modulfilter

~~~{raw} html
<div class="vba-marks"><span class="badge new">0.6</span></div>
~~~

<!-- setup -->

~~~{raw} html
<p>Mit <code data-fixed="">--include</code> und <code data-fixed="">--exclude</code> bestimmst du, welche Module ein Befehl verarbeitet. Beide Optionen stehen für <code data-fixed="">edit</code>, <code data-fixed="">export</code> und <code data-fixed="">import</code> zur Verfügung.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import --include "mod_10*.bas" helper.cls        <span class="c"># nur deine Änderungen</span>
<span class="p">PS&gt; </span>excel-vba edit --exclude "Vendor_*" LockedForm.frm         <span class="c"># diese Module auslassen</span>
<span class="p">PS&gt; </span>excel-vba export --rubberduck-folders --include "Utils/*"  <span class="c"># ein einzelner Ordner</span></pre>
~~~

~~~{raw} html
<p>Als Muster kannst du einen Namen oder einen Ausdruck mit den üblichen Platzhaltern der Shell (<code data-fixed="">*</code>, <code data-fixed="">?</code>) angeben. vba-edit vergleicht das Muster mit dem Modulnamen (<code data-fixed="">Module1</code>), dem Dateinamen (<code data-fixed="">Helpers_*.cls</code>) und dem Pfad relativ zum VBA-Ordner (<code data-fixed="">Utils/*</code>). Gross- und Kleinschreibung spielen dabei keine Rolle.</p>
~~~

~~~{raw} html
<ul>
<li><code data-fixed="">--include</code> wählt nur passende Module aus. Anschliessend entfernt <code data-fixed="">--exclude</code> passende Module aus der Auswahl. Treffen beide Filter zu, hat der Ausschluss Vorrang.</li>
<li>Du kannst für beide Optionen mehrere Muster angeben und jede Option wiederholen. Setze Muster mit <code data-fixed="">*</code> in Anführungszeichen, damit die Shell sie unverändert weitergibt.</li>
<li>In einer <code data-fixed="">edit</code>-Sitzung gilt der Filter für den ersten Export und für alle späteren Dateiänderungen, auch für Löschvorgänge. Ausgeschlossene Module und ihre Dateien bleiben unverändert.</li>
<li class="muted">Bis einschliesslich 0.6.0a4 gibt es eine Ausnahme. Beim Wechsel des <a href="headers.html">Header-Modus</a> löscht vba-edit auch die <code data-fixed="">.header</code>-Dateien ausgeschlossener Module. Wechsle bei diesen Versionen den Header-Modus nicht, solange ein Filter aktiv ist. Der Fehler wurde <a href="versions.html#after-a4">nach 0.6.0a4</a> behoben.</li>
<li>Bei einer UserForm gilt für die <code data-fixed="">.frx</code>-Datei dieselbe Auswahl wie für die zugehörige <code data-fixed="">.frm</code>-Datei.</li>
</ul>
~~~

~~~{raw} html
<div class="term" data-cast="filter">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Zwei Module importieren und die Dokumentmodule beim Export auslassen</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba import -f Budget.xlsm --vba-directory src --include "Rep*" Helpers.bas
PS C:\Projects\budget&gt; excel-vba export -f Budget.xlsm --vba-directory modules-only --exclude "Sheet*" ThisWorkbook</pre>
</div>
~~~

~~~{raw} html
<p>In einer <a href="config.html">Konfigurationsdatei</a> gibst du dieselben Filter als Listen an. Muster auf der Befehlszeile ersetzen die jeweiligen Listen aus der Konfigurationsdatei vollständig.</p>
~~~

~~~{raw} html
<pre data-fixed="">include = [<span class="s">"Module1"</span>, <span class="s">"Helpers_*.cls"</span>, <span class="s">"Utils/*"</span>]
exclude = [<span class="s">"Vendor_*"</span>, <span class="s">"LockedForm.frm"</span>]</pre>
~~~
