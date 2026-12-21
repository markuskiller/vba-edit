# Schnelleinstieg

~~~{raw} html
<p class="lede">In fünf Schritten und rund fünf Minuten richtest du vba-edit ein. Danach aktualisiert sich der Code in <span data-app-name="">Excel</span>, sobald du eine Datei im Editor speicherst. Du kannst deinen VBA-Code dann auch mit Git verwalten.</p>
~~~

<!-- setup -->

(get)=
## vba-edit einrichten

~~~{raw} html
<p>Du brauchst Windows und eine Desktopversion von Microsoft Office. Die Registerkarten zeigen, wie du die <strong>neueste stabile Version</strong> erhältst. Für die Version dieses Schnelleinstiegs folge der <a href="install.html#install-version">Anleitung für vba-edit<!-- edition --></a>.</p>
~~~

~~~{raw} html
<div class="tabs">
<div aria-label="Startmöglichkeiten für vba-edit" class="tablist" role="tablist">
<button type="button">uvx ohne Installation</button>
<button type="button">pip</button>
<button type="button">Windows .exe</button>
</div>
<div class="tabpanel">
<p>Wenn du <a href="https://docs.astral.sh/uv/">uv</a> hast, stelle jedem Befehl <code data-fixed="">uvx</code> voran. Beim ersten Aufruf lädt uvx das Werkzeug herunter und verwendet danach die lokale Kopie. Mit <code data-fixed="">uvx excel-vba@latest</code> holst du die neueste Version.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>uvx excel-vba --help</pre>
</div>
<div class="tabpanel">
<p>Mit Python ab Version 3.11 installierst du alle vier Werkzeuge mit einem einzigen Paket.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>pip install -U vba-edit
<span class="p">PS&gt; </span>excel-vba --help</pre>
</div>
<div class="tabpanel">
<p>Auch ohne Python kannst du vba-edit nutzen. Lade <code data-fixed="">excel-vba.exe</code>, <code data-fixed="">word-vba.exe</code>, <code data-fixed="">powerpoint-vba.exe</code> oder <code data-fixed="">access-vba.exe</code> unter <strong>Assets</strong> in der <a href="https://github.com/markuskiller/vba-edit/releases/latest">neuesten Version</a> herunter. Öffne im Downloadordner ein Terminal und starte die Datei. In PowerShell musst du dem Dateinamen <code data-fixed="">.\</code> voranstellen.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>.\excel-vba.exe --help</pre>
<p class="muted">Die Programme sind nicht digital signiert. Deshalb kann Windows SmartScreen beim ersten Start eine Warnung anzeigen. Die <a href="https://github.com/markuskiller/vba-edit/blob/main/SECURITY_VERIFICATION.md">Anleitung zur Überprüfung</a> zeigt dir, wie du die SHA-256-Prüfsummen kontrollierst.</p>
</div>
</div>
~~~

~~~{raw} html
<div class="callout">
<p class="callout-title">Versionsnummer prüfen</p>
<p>Führe vor dem nächsten Schritt <code>excel-vba --version</code> aus. Bei älteren Versionen musst du vor dem Aufruf von <code data-fixed="">check</code> einige Vorsichtsmassnahmen treffen.</p>
</div>
~~~

(trust)=
## Zugriff auf das VBA-Projekt erlauben

~~~{raw} html
<div data-only="excel word powerpoint">
<p>Office lässt andere Programme erst auf den VBA-Code zugreifen, wenn du es erlaubst. Aktiviere dazu in <span data-app-name="">Excel</span> das folgende Kontrollkästchen.</p>
<p aria-label="Menüpfad in Office" class="crumbs"><span>Datei</span><i>›</i><span>Optionen</span><i>›</i><span>Trust Center</span><i>›</i><span>Einstellungen für das Trust Center…</span><i>›</i><span>Makroeinstellungen</span><i>›</i><span>☑ Zugriff auf das VBA-Projektobjektmodell vertrauen</span></p>
<p>Prüfe die Einstellung anschliessend mit vba-edit.</p>
</div>
~~~

~~~{raw} html
<div data-only="access" hidden="">
<p>In Access gibt es kein Kontrollkästchen «Zugriff auf das VBA-Projektobjektmodell vertrauen». Access muss der Datenbank vertrauen. Lege die Datei an einem <strong>vertrauenswürdigen Speicherort</strong> ab (Datei › Optionen › Trust Center › Einstellungen für das Trust Center… › Vertrauenswürdige Speicherorte) oder aktiviere den Inhalt, wenn Access dich dazu auffordert.</p>
<p>Prüfe anschliessend, ob vba-edit auf das VBA-Projekt zugreifen kann.</p>
</div>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Für 0.5.1 bis 0.6.0a4 zuerst <span data-app-name="">Excel</span> schliessen und in einen leeren Ordner wechseln</p>
<p>In 0.5.1 und den Vorabversionen bis und mit 0.6.0a4 legt die Prüfung im aktuellen Ordner eine Datei namens <code data-fixed="">test</code> im Format deiner Anwendung an (<code data-fixed="">test.xlsm</code>, <code data-fixed="">test.docm</code>, <code data-fixed="">test.pptm</code> oder <code data-fixed="">test.accdb</code>). Eine bereits vorhandene Datei mit demselben Namen wird überschrieben oder gelöscht. Am Ende schliesst vba-edit <span data-app-name="">Excel</span>. Führe die Prüfung deshalb in einem leeren Ordner aus und schliesse <span data-app-name="">Excel</span> vorher. Neuere Versionen verwenden einen temporären Ordner und lassen <span data-app-name="">Excel</span> geöffnet, wenn du es bereits gestartet hast.</p>
</div>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check</pre>
~~~

~~~{raw} html
<div class="term" data-cast="check">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">check</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba check</pre>
</div>
~~~

~~~{raw} html
<p>Wenn in der letzten Zeile <em>enabled</em> steht, ist der Zugriff erlaubt. Mit <code>excel-vba check all</code> prüfst du alle vier Anwendungen auf einmal.</p>
~~~

(edit)=
## Bearbeitung starten

~~~{raw} html
<p>Erstelle eine Sicherungskopie deiner Datei mit Makros. Öffne ein Terminal in einem neuen Ordner, der nur deine vertrauenswürdige Arbeitskopie enthält. Ersetze im folgenden Befehl den Dateinamen durch deinen eigenen. Für <a href="headers.html">UserForms oder eigene Klassenattribute</a> ergänze <code data-fixed="">edit</code> und <code data-fixed="">export</code> von Anfang an mit <code data-fixed="">--in-file-headers</code>.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src</pre>
~~~

~~~{raw} html
<div class="term" data-cast="edit" data-running="" data-steps="0-2">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Start von edit</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src</pre>
</div>
~~~

~~~{raw} html
<p>vba-edit hat die Datei in <span data-app-name="">Excel</span> geöffnet und jedes Modul als eigene Datei in <code data-fixed="">src</code> gespeichert. Nun überwacht vba-edit diesen Ordner, bis du die Sitzung beendest.</p>
~~~

~~~{raw} html
<div class="callout">
<p class="callout-title">Noch kürzer</p>
<p>Ohne <code data-fixed="">-f</code> verwendet vba-edit die <span data-app-noun="">Excel-Datei</span>, die gerade in <span data-app-name="">Excel</span> aktiv ist. Lässt du <code data-fixed="">--vba-directory</code> weg, landen die Moduldateien im selben Ordner wie das Dokument.</p>
</div>
~~~

(save)=
## Code ändern, speichern und prüfen

~~~{raw} html
<p>Öffne den Ordner <code data-fixed="">src</code> in deinem Editor. Füge in einer <code data-fixed="">.bas</code>- oder <code data-fixed="">.cls</code>-Datei einen Kommentar ein und speichere die Datei. Sobald im Terminal <code data-fixed="">Successfully processed</code> erscheint, drücke in <span data-app-name="">Excel</span> <kbd>Alt</kbd>+<kbd>F11</kbd>, um die Änderung zu sehen. Die Aufzeichnung zeigt eine Änderung an <code data-fixed="">Reporting.bas</code> und das Anlegen eines neuen Moduls.</p>
~~~

~~~{raw} html
<div class="term" data-cast="edit" data-running="" data-steps="2-6">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">edit nach zweimaligem Speichern</span></div>
<pre class="term-body" tabindex="0">1 change detected
Processing changes in Reporting.bas
Successfully processed: Reporting.bas</pre>
</div>
~~~

~~~{raw} html
<div class="split">
<div>
<div aria-label="Reporting.bas im Code-Editor" class="editor">
<div class="editor-tabs"><span class="on">Reporting.bas</span><span>Forecast.bas</span></div>
<pre><span class="ln"><span class="c">'@Folder("Reports")</span></span><span class="ln"><span class="k">Option Explicit</span></span><span class="ln"> </span><span class="ln"><span class="k">Public Sub</span> BuildMonthlyReport()</span><span class="ln">    <span class="k">Dim</span> total <span class="k">As Currency</span></span><span class="ln">    total = SumColumn(Sheet1.Range(<span class="s">"B2:B13"</span>))</span><span class="ln">    Sheet1.Range(<span class="s">"B14"</span>).Value = total</span><span class="ln hl">    MsgBox <span class="s">"Total spend: "</span> &amp; FormatMoney(total)</span><span class="ln"><span class="k">End Sub</span></span></pre>
</div>
<p class="muted">In deinem Editor siehst du die Änderung in Zeile 8. Der Ausschnitt hier zeigt den Quelltext.</p>
</div>
<figure>
<div class="shot"><button aria-label="Bildschirmfoto vergrössern" type="button"><img alt="VBA-Editor mit der geänderten MsgBox-Zeile im Modul Reporting" height="720" loading="lazy" src="_static/img/vbe-synced.png" width="1200"/></button></div>
<figcaption><b>Bildschirmfoto aus Office.</b> Nach dem Speichern siehst du die neue Zeile im VBA-Editor. Die Aufnahme stammt aus einer deutschsprachigen Office-Installation.</figcaption>
</figure>
</div>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Änderungen in eine Richtung</p>
<p>Standardmässig überträgt <code data-fixed="">edit</code> Änderungen nur von den Dateien nach Office. Code, den du während der Sitzung im VBA-Editor eingibst, bleibt dort, bis du ihn mit <code data-fixed="">export</code> exportierst. Löschst du die Datei eines Moduls, wird auch das Modul in Office gelöscht. Wie du in beide Richtungen synchronisierst, erfährst du im Kapitel zum experimentellen Modus <a href="bidirectional.html"><code data-fixed="">--bidirectional</code></a>.</p>
</div>
~~~

(keep)=
## Sitzung beenden und Änderungen mit Git verfolgen

~~~{raw} html
<p>Drücke im Terminal <kbd>Ctrl</kbd>+<kbd>C</kbd>, um die Sitzung zu beenden. Die Datei bleibt in <span data-app-name="">Excel</span> geöffnet. Deine Änderungen sind bereits gespeichert.</p>
<p>Verwende für OneDrive und SharePoint den lokalen Pfad. Klicke im Explorer mit der rechten Maustaste auf den VBA-Ordner und wähle <strong>Immer auf diesem Gerät behalten</strong>. Kann der nächste Befehl den lokalen Pfad nicht bestätigen, speichere und schliesse das Dokument. Wiederhole dann den Befehl mit <code data-fixed="">--file</code> und dem lokalen Pfad.</p>
~~~

~~~{raw} html
<div class="term" data-cast="edit" data-steps="6-8">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Ende von edit</span></div>
<pre class="term-body" tabindex="0">^C
Stopping VBA editor...
VBA editor stopped.</pre>
</div>
~~~

Dein VBA-Code liegt jetzt in Textdateien vor. Lege in Git einen ersten Commit mit dem exportierten Ordner an. Danach zeigt dir Git jede Änderung Zeile für Zeile als Diff an.

~~~{raw} html
<div class="term" data-cast="git" data-steps="2">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Ausgangsstand, Änderung und Diff in Git</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; git init -q -b main
PS C:\Projects\budget&gt; git add src
PS C:\Projects\budget&gt; git commit -q -m "Baseline export of Budget.xlsm"</pre>
</div>
~~~

## Wie weiter?

~~~{raw} html
<div class="vba-next">
<a class="card" href="headers.html"><h3>Verwendest du UserForms oder Klassenattribute?</h3><p>Wähle vor dem Export eine Header-Option, damit das Layout deiner Formulare beim erneuten Import erhalten bleibt.</p><span class="card-cmd">--in-file-headers</span></a>
<a class="card" href="config.html"><h3>Immer wieder dieselben Optionen?</h3><p>Speichere sie in einer Konfigurationsdatei. Mit der grafischen Oberfläche erstellst du sie in wenigen Schritten.</p><span class="card-cmd">excel-vba config-gen</span></a>
<a class="card" href="editor-setup.html"><h3>Editor einrichten</h3><p>Mit zwei Einstellungen verwendet VS Code für VBA-Dateien die passende Zeichenkodierung und Syntaxhervorhebung.</p><span class="card-cmd">"files.encoding": "windows1252"</span></a>
</div>
~~~
