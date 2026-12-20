# Bidirektionale Bearbeitung

~~~{raw} html
<div class="vba-marks"><span class="badge exp">experimentell</span> <span class="badge new">0.6</span></div>
~~~

<!-- setup -->

~~~{raw} html
<p>In einer normalen <code data-fixed="">edit</code>-Sitzung überträgt vba-edit den Code nur von den Dateien nach Office. Mit <code data-fixed="">--bidirectional</code> schreibt es auch Änderungen aus dem VBA-Editor in deine Dateien zurück. Korrigierst du im Debugger eine Zeile und wechselst dann in deinen Editor, findest du dort bereits die korrigierte Zeile.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --bidirectional --in-file-headers</pre>
~~~

~~~{raw} html
<div class="callout exp">
<p class="callout-title">Experimentell</p>
<p>Dieser Modus ist neu. Wenn unklar ist, welche Fassung gelten soll, hält vba-edit vorsichtshalber an und fragt nach. Wir haben den Modus in Excel, Word, PowerPoint und Access getestet. Bisher gibt es damit aber deutlich weniger Praxiserfahrung als mit der Synchronisation in eine Richtung. Verwende ihn nur für Projekte unter Versionskontrolle.</p>
</div>
~~~

## So entscheidet vba-edit, was es übernimmt

Für jedes Modul merkt sich vba-edit den letzten Stand, bei dem der Code in der Datei und in Office übereinstimmte. Dieser Stand dient als Vergleichsbasis. Eine Änderung wird nur dann übertragen, wenn die andere Seite noch diesem Stand entspricht.

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Datei im Vergleich zur Basis</th><th>Office im Vergleich zur Basis</th><th>Ergebnis</th></tr></thead>
<tbody>
<tr><td>Geändert</td><td>Unverändert</td><td class="yes">vba-edit importiert die Datei in Office.</td></tr>
<tr><td>Unverändert</td><td>Geändert</td><td class="yes">vba-edit exportiert den Code aus Office in die Datei.</td></tr>
<tr><td>Geändert</td><td>Gleiche Änderung</td><td class="yes">Der gemeinsame Stand wird ohne Übertragung zur neuen Vergleichsbasis.</td></tr>
<tr><td>Geändert</td><td>Andere Änderung</td><td class="part">Die Synchronisation des Moduls pausiert wegen eines Konflikts.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p><strong>Wann werden Änderungen übertragen?</strong> Eine gespeicherte Datei gelangt nach zwei Prüfungen ohne weitere Änderung in Office. Das dauert etwa fünf Sekunden. Änderungen aus dem VBA-Editor schreibt vba-edit in die Datei, sobald die Office-Anwendung den Fokus verliert, etwa wenn du in deinen Editor wechselst. Bleibst du in Office, erfolgt die Übertragung ebenfalls nach rund fünf Sekunden ohne weitere Änderung.</p>
~~~

~~~{raw} html
<div class="term" data-cast="bidirectional">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">In beide Richtungen synchronisieren und einen Konflikt lösen</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src --bidirectional --in-file-headers
PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src --bidirectional --in-file-headers --sync-resolve files --sync-component Reporting</pre>
<p class="term-foot">In dieser Aufnahme nahm ein Skript die Änderungen im VBA-Editor über die Office-Automatisierung vor. Da der Fokus dabei nicht wechselte, erfolgte der erste Export erst nach Ablauf der Wartezeit.</p>
</div>
~~~

## Was wird synchronisiert?

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Komponente</th><th>In beide Richtungen?</th></tr></thead>
<tbody>
<tr><td>Standardmodule</td><td class="yes">Ja, in allen vier Anwendungen</td></tr>
<tr><td>Code von Arbeitsmappen und Tabellenblättern in Excel sowie <code data-fixed="">ThisDocument</code> in Word</td><td class="yes">Ja</td></tr>
<tr><td>Neues Standardmodul, in Office oder als Datei angelegt</td><td class="yes">Ja. In Access musst du ein neues Modul zuerst in Access speichern.</td></tr>
<tr><td>Klassenmodule und UserForms</td><td class="no">Nein. Beim Start meldet vba-edit diese Komponenten als ausgeschlossen.</td></tr>
<tr><td>Code von Formularen und Berichten in Access</td><td class="no">Nein</td></tr>
<tr><td>Verweise sowie Änderungen, die nur ausgeblendete Attribute betreffen</td><td class="no">Nein</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Ausgeschlossene Komponenten bleiben während der Sitzung unberührt. Um sie zu ändern, beende die Sitzung und verwende <code data-fixed="">import</code> oder <code data-fixed="">edit</code> mit Synchronisation in eine Richtung.</p>
<p>Modulnamen dürfen auch Buchstaben ausserhalb des ASCII-Zeichensatzes enthalten, etwa <code data-fixed="">Grüsse</code>. Welche Namen Office akzeptiert, hängt von der Windows-Codepage ab. Eignet sich ein Name nicht als sicherer Dateiname, warnt vba-edit und überspringt dieses Modul.</p>
~~~

## Wann pausiert die Synchronisation?

Bis du dich entscheidest, lässt vba-edit das betroffene Modul auf beiden Seiten unverändert. Die anderen Module werden weiter synchronisiert. Für ein einzelnes Modul pausiert die Synchronisation in folgenden Fällen.

~~~{raw} html
<ul>
<li>Seit dem letzten gemeinsamen Stand hat sich der Code auf beiden Seiten unterschiedlich geändert.</li>
<li>Ein Modul fehlt in Office oder die zugehörige Datei wurde gelöscht, umbenannt oder verschoben. In diesem Modus löscht vba-edit nie selbst etwas.</li>
<li>Der Header oder der Modultyp hat sich geändert.</li>
<li>Beim Import würden Attribute von Prozeduren oder anderen Modulmitgliedern verloren gehen.</li>
<li>Beim Start weichen die Datei und der Code in Office vom Stand am Ende der letzten Sitzung ab. Das kann etwa passieren, wenn du ein Dokument ohne Speichern schliesst und später wieder öffnest.</li>
</ul>
~~~

~~~{raw} html
<p>Bei jeder Pause speichert vba-edit beide Fassungen und die Vergleichsbasis unter <code data-fixed="">&lt;vba-directory&gt;\.vba-edit\conflicts\</code>. Den genauen Pfad findest du in der Meldung. Vergleiche die Fassungen mit deinem Diff-Werkzeug. Wie du die Synchronisation fortsetzt, hängt vom Grund für die Pause ab.</p>
~~~

(paused)=
## Synchronisation fortsetzen

~~~{raw} html
<p>Bei einem Konflikt im <em>Code</em> eines Moduls startest du die Sitzung neu und gibst an, welche Seite gelten soll.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --bidirectional --in-file-headers --sync-resolve office --sync-component Module1</pre>
~~~

~~~{raw} html
<p>Mit <code data-fixed="">--sync-resolve office</code> behältst du den Code aus Office und schreibst ihn in die Datei. Mit <code data-fixed="">--sync-resolve files</code> behältst du deine Datei und importierst sie. Die Auswahl gilt nur für die mit <code data-fixed="">--sync-component</code> angegebene Komponente. Bei mehreren Konflikten startest du die Sitzung für jede Komponente einmal neu. <code data-fixed="">--force-overwrite</code> löst keine Konflikte.</p>
~~~

Betrifft der Konflikt den Speicherort, den Namen oder das Vorhandensein eines Moduls, reichen diese beiden Optionen allein unter Umständen nicht aus. Je nach Ursache musst du zuerst selbst eingreifen.

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Grund für die Pause</th><th>So gehst du vor</th></tr></thead>
<tbody>
<tr><td>Der Code hat sich auf beiden Seiten geändert oder Datei und Office unterscheiden sich beim Start.</td><td>Starte die Sitzung mit <code data-fixed="">--sync-resolve office</code> oder <code data-fixed="">--sync-resolve files</code> neu.</td></tr>
<tr><td>Die Datei wurde gelöscht. Das Modul ist in Office noch vorhanden.</td><td>Um die Datei wiederherzustellen, starte die Sitzung mit <code data-fixed="">--sync-resolve office</code> neu.</td></tr>
<tr><td>Das Standardmodul wurde in Office entfernt. Die Datei ist noch vorhanden.</td><td>Um das Modul wiederherzustellen, starte die Sitzung mit <code data-fixed="">--sync-resolve files</code> neu.</td></tr>
<tr><td>Du möchtest das Modul endgültig entfernen.</td><td>Lösche das Modul im VBA-Editor und die zugehörige Datei. <a href="bidirectional.html#reset-state">Setze dann den Sitzungsstatus zurück</a>.</td></tr>
<tr><td>Die Datei wurde umbenannt.</td><td>Gib der Datei ihren ursprünglichen Namen zurück und <a href="bidirectional.html#reset-state">setze den Sitzungsstatus zurück</a>. Willst du das Modul umbenennen, ändere seinen Namen im VBA-Editor. Dadurch entsteht eine neue Datei. Lösche die alte Datei und setze den Sitzungsstatus zurück.</td></tr>
<tr><td>Die Datei wurde in einen anderen Ordner verschoben (<code data-fixed="">--rubberduck-folders</code>).</td><td>Um die Verschiebung rückgängig zu machen, verschiebe die Datei zurück und starte die Sitzung mit <code data-fixed="">--sync-resolve office</code> neu. Willst du den neuen Ordner beibehalten, trage ihn im VBA-Editor in die <code data-fixed="">'@Folder</code>-Annotation des Moduls ein und starte die Sitzung mit <code data-fixed="">--sync-resolve office</code> neu.</td></tr>
<tr><td>Die <code data-fixed="">'@Folder</code>-Annotation wurde im VBA-Editor geändert.</td><td>Lösche die Datei im alten Ordner und starte die Sitzung mit <code data-fixed="">--sync-resolve office</code> neu. vba-edit schreibt die Datei in den neuen Ordner.</td></tr>
<tr><td>Der Header in der Datei wurde geändert.</td><td>In diesem Modus werden keine Header importiert. Mit <code data-fixed="">--sync-resolve office</code> bringst du die Datei wieder auf den Stand von Office.</td></tr>
<tr><td>Die Datei wurde geändert und das Modul enthält Attribute von Prozeduren oder anderen Modulmitgliedern.</td><td>vba-edit lehnt <code data-fixed="">--sync-resolve files</code> ab, weil beim Import die Attribute verloren gingen. Nimm die Änderung im VBA-Editor vor und starte die Sitzung mit <code data-fixed="">--sync-resolve office</code> neu. Dabei wird die Datei überschrieben. Deine bearbeitete Fassung bleibt im Konfliktordner erhalten.</td></tr>
</tbody>
</table></div>
~~~

(reset-state)=
## Sitzungsstatus zurücksetzen

~~~{raw} html
<p>Wenn ein Modul auf beiden Seiten fehlt, gibt es keinen Konflikt mehr zu lösen. Die Sitzung kennt das Modul aber noch und meldet weiterhin eine Pause. Um von vorne zu beginnen, beende die Sitzung, lösche <code data-fixed="">&lt;vba-directory&gt;\.vba-edit\state.json</code> und starte die Sitzung ohne <code data-fixed="">--sync-resolve</code> neu. Für jedes Modul mit identischem Code in der Datei und in Office übernimmt vba-edit diesen Stand als neue Vergleichsbasis. Unterscheiden sich die Fassungen oder gibt es das Modul nur auf einer Seite, pausiert die Synchronisation des Moduls bereits beim Start. Mit <code data-fixed="">--sync-resolve</code> löst du den Konflikt wie oben beschrieben.</p>
~~~

## Was du im Alltag beachten solltest

~~~{raw} html
<ul>
<li><strong>Behalte die Einstellungen bei.</strong> Verwende beim Neustart dieselben Optionen für Kodierung, Header und Ordner. Sie sind im Sitzungsstatus gespeichert. Mit abweichenden Einstellungen lässt sich die Sitzung nicht fortsetzen.</li>
<li><strong>Bewahre den Ordner <code data-fixed="">.vba-edit\</code> auf.</strong> Er enthält die Vergleichsstände und Sicherungskopien zur Wiederherstellung. Trage ihn in <code data-fixed="">.gitignore</code> ein und lösche ihn zwischen den Sitzungen nicht.</li>
<li><strong>Jeder Import speichert das Dokument.</strong> In Excel, Word und PowerPoint wird das ganze Dokument gespeichert, auch wenn du an anderer Stelle etwas geändert hast. In Access wird das geänderte Modul gespeichert.</li>
<li><strong>Exporte können ungespeicherten Code enthalten.</strong> vba-edit schreibt den Code, den du im VBA-Editor siehst, in die Datei, auch wenn du das Dokument noch nicht gespeichert hast.</li>
<li><strong>Ungespeicherte Änderungen im externen Editor bleiben unsichtbar.</strong> vba-edit erfasst deine Änderungen erst, wenn du die Datei speicherst. Bearbeite ein Modul jeweils nur auf einer Seite.</li>
<li><strong>Makros haben Vorrang.</strong> Die Synchronisation wartet, solange ein Makro läuft oder im Debugger angehalten ist.</li>
<li><strong>Sitzung beenden.</strong> Mit <kbd>Ctrl</kbd>+<kbd>C</kbd> beendest du die Sitzung. Office bleibt geöffnet. Falls die Synchronisation einzelner Module noch pausiert oder aussteht, endet der Befehl mit einem Exitcode ungleich null.</li>
</ul>
~~~

~~~{raw} html
<p>Dieser Modus lässt sich weder mit <code data-fixed="">--xlwings</code> noch mit <code data-fixed="">--with-references</code> oder <code data-fixed="">--detect-encoding</code> kombinieren. In der Konfigurationsdatei aktivierst du ihn mit <code data-fixed="">bidirectional = true</code>.</p>
~~~

~~~{raw} html
<p class="muted">Wenn Excel, Word oder PowerPoint den Code seit dem letzten Speichern als unverändert melden, liest vba-edit ihn zwischen den Synchronisationen nicht erneut ein. Das spart bei den Prüfungen im Hintergrund vor allem in grossen Projekten Rechenzeit. Diese Optimierung kam nach 0.6.0a4 hinzu.</p>
~~~
