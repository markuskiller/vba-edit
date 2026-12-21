# check

<!-- setup -->

Prüft, ob die Anwendung vba-edit den Zugriff auf VBA-Projekte erlaubt. Falls der Zugriff gesperrt ist, erfährst du, was du ändern musst. Eine erfolgreiche Prüfung endet mit Exitcode 0, ein Fehler mit Exitcode 1. `check all` überspringt fehlende Anwendungen und endet mit Exitcode 1, wenn keine Anwendung installiert ist oder eine Prüfung fehlschlägt.

Beachte bei 0.5.1 bis und mit 0.6.0a4 die [Vorsichtsmassnahmen vor der Prüfung](versions.md#after-a4).

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check          <span class="c"># diese Anwendung</span>
<span class="p">PS&gt; </span>excel-vba check all      <span class="c"># Excel, Word, PowerPoint und Access</span></pre>
~~~

Für die Prüfung legt vba-edit eine Testdatei in einem eigenen temporären Ordner an und versucht, ihr VBA-Projekt zu lesen. Anschliessend schliesst es die Testdatei und entfernt den Ordner. Bei Bedarf startet es die Anwendung und schliesst sie danach wieder. Hast du die Anwendung bereits geöffnet, bleibt sie offen und deine Dokumente bleiben unverändert. Ist in Access bereits eine Datenbank geöffnet, prüft vba-edit deren VBA-Projekt und legt nichts an.
