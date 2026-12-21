# check

<!-- setup -->

Prüft, ob die Anwendung vba-edit den Zugriff auf VBA-Projekte erlaubt. Falls der Zugriff gesperrt ist, erfährst du, was du ändern musst. Eine erfolgreiche Prüfung endet mit Exitcode 0, ein Fehler mit Exitcode 1. `check all` überspringt fehlende Anwendungen und endet mit Exitcode 1, wenn keine Anwendung installiert ist oder eine Prüfung fehlschlägt.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check          <span class="c"># diese Anwendung</span>
<span class="p">PS&gt; </span>excel-vba check all      <span class="c"># Excel, Word, PowerPoint und Access</span></pre>
~~~

Für die Prüfung legt vba-edit eine Testdatei in einem eigenen temporären Ordner an und versucht, ihr VBA-Projekt zu lesen. Anschliessend schliesst es die Testdatei und entfernt den Ordner. Bei Bedarf startet es die Anwendung und schliesst sie danach wieder. Hast du die Anwendung bereits geöffnet, bleibt sie offen und deine Dokumente bleiben unverändert. Ist in Access bereits eine Datenbank geöffnet, prüft vba-edit deren VBA-Projekt und legt nichts an.

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Bis 0.6.0a4 die Anwendung schliessen und einen leeren Ordner verwenden</p>
<p>In 0.5.1 und den Vorabversionen bis einschliesslich 0.6.0a4 legt vba-edit die Testdatei als <code data-fixed="">test.xlsm</code>, <code data-fixed="">test.docm</code>, <code data-fixed="">test.pptm</code> oder <code data-fixed="">test.accdb</code> im aktuellen Ordner an. Eine bereits vorhandene Datei mit demselben Namen wird überschrieben oder gelöscht. Am Ende schliesst vba-edit die Anwendung, selbst wenn du sie zuvor geöffnet hattest. Schliesse bei diesen Versionen vorab die Anwendung und führe <code data-fixed="">check</code> in einem leeren Ordner aus. Das Problem ist <a href="versions.html#after-a4">nach 0.6.0a4</a> behoben.</p>
</div>
~~~
