# check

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

Prüft, ob die Anwendung vba-edit den Zugriff auf VBA-Projekte erlaubt. Falls der Zugriff gesperrt ist, erfährst du, was du ändern musst.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check          <span class="c"># diese Anwendung</span>
<span class="p">PS&gt; </span>excel-vba check all      <span class="c"># Excel, Word, PowerPoint und Access</span></pre>
~~~

~~~{raw} html
<p>Die Prüfung erstellt im aktuellen Ordner eine Testdatei (je nach Anwendung <code data-fixed="">test.xlsm</code>, <code data-fixed="">test.docm</code>, <code data-fixed="">test.pptm</code> oder <code data-fixed="">test.accdb</code>), versucht, das VBA-Projekt zu lesen, und löscht die Datei wieder. Sie startet die Anwendung bei Bedarf und schliesst sie am Ende.</p>
~~~

~~~{raw} html
<div class="callout warn"><p class="callout-title">Anwendung schliessen und leeren Ordner verwenden</p><p>Eine bereits vorhandene Datei mit demselben Namen wird überschrieben oder gelöscht. Die Anwendung wird auch dann geschlossen, wenn du sie schon geöffnet hattest. Führe <code>check</code> deshalb in einem leeren Ordner aus, nachdem du deine Dokumente gespeichert und geschlossen hast.</p></div>
~~~
