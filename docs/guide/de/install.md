# Installation

<!-- setup -->

~~~{raw} html
<p>Du brauchst Windows und die Desktopversion deiner Office-Anwendung. Für uvx oder pip brauchst du mindestens Python 3.11. Falls du Python 3.10 verwendest, beachte die <a href="versions.html#upgrade-config">Hinweise zum Umstieg</a>.</p>
<p>Die Registerkarten zeigen, wie du die <strong>neueste stabile Version</strong> erhältst. Für die Version dieser Dokumentation folge der <a href="#install-version">Anleitung für eine bestimmte Version</a>.</p>
~~~

~~~{raw} html
<div class="tabs">
<div aria-label="Startmöglichkeiten für vba-edit" class="tablist" role="tablist">
<button type="button">uvx</button>
<button type="button">pip</button>
<button type="button">Windows .exe</button>
</div>
<div class="tabpanel">
<p>Wenn <a href="https://docs.astral.sh/uv/">uv</a> installiert ist, kannst du mit <code data-fixed="">uvx</code> ein Werkzeug starten, ohne es zu installieren. So probierst du vba-edit am schnellsten aus.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>uvx excel-vba edit -f Budget.xlsm
<span class="p">PS&gt; </span>uvx word-vba export -f Letter.docm</pre>
<p>Beim ersten Aufruf lädt uvx die neueste stabile Version herunter. Danach verwendet es die lokale Kopie. Um eine neue Version abzurufen, hänge <code data-fixed="">@latest</code> an den Namen des Werkzeugs an. Prüfe im Zweifelsfall die Versionsnummer.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>uvx excel-vba@latest --version    <span class="c"># neueste Version laden und Versionsnummer anzeigen</span>
<span class="p">PS&gt; </span>uvx excel-vba --version           <span class="c"># Version, die uvx ohne Zusatz startet</span></pre>
<p class="muted">Hast du ein Werkzeug mit <code data-fixed="">uv tool install</code> installiert, verwendet <code data-fixed="">uvx</code> diese Installation. Mit <code data-fixed="">uv tool upgrade</code> aktualisierst du sie.</p>
</div>
<div class="tabpanel">
<p>Ein einziges Paket installiert alle vier Werkzeuge in deiner Python-Umgebung.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>pip install -U vba-edit</pre>
<p>Für den optionalen <a href="apps.html#apps-excel">xlwings-Wrapper</a> für Excel brauchst du zusätzlich xlwings. Mit <code data-fixed="">pip install -U "vba-edit[all]"</code> installierst du es gleich mit.</p>
</div>
<div class="tabpanel">
<p>Für die eigenständigen Programme brauchst du kein Python. Du findest sie unter <strong>Assets</strong> in der <a href="https://github.com/markuskiller/vba-edit/releases/latest">neuesten Version</a>. Lade je nach Anwendung <code data-fixed="">excel-vba.exe</code>, <code data-fixed="">word-vba.exe</code>, <code data-fixed="">powerpoint-vba.exe</code> oder <code data-fixed="">access-vba.exe</code> herunter.</p>
<p>Die Windows-Programme enthalten das optionale Paket xlwings nicht. Wenn du <code data-fixed="">--xlwings</code> für Excel verwenden möchtest, installiere <code data-fixed="">vba-edit[all]</code> in einer Python-Umgebung.</p>
<p>Öffne ein Terminal im Ordner mit den heruntergeladenen Dateien. Stelle dem Dateinamen <code data-fixed="">.\</code> voran, damit PowerShell das Programm aus dem aktuellen Ordner startet. Möchtest du die Programme aus jedem Ordner aufrufen können, füge den Installationsordner zu <code data-fixed="">PATH</code> hinzu und lasse <code data-fixed="">.\</code> weg.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>.\excel-vba.exe --version</pre>
<p>Die Programme sind nicht digital signiert. Windows SmartScreen und manche Antivirenprogramme warnen vor unsignierten Programmen. Die <a href="https://github.com/markuskiller/vba-edit/blob/main/SECURITY_VERIFICATION.md">Anleitung zur Überprüfung</a> zeigt dir, wie du die veröffentlichten SHA-256-Prüfsummen und Build-Bescheinigungen prüfst. Hintergründe findest du in <a href="https://github.com/markuskiller/vba-edit/issues/24">Issue 24</a>.</p>
<p>Um zu sehen, welche Python-Pakete beim Erstellen der Windows-Programme zum Einsatz kamen, lade <code data-fixed="">SBOM.txt</code> aus derselben Veröffentlichung herunter. Die Datei enthält die Paketversionen und den Commit des Builds.</p>
</div>
</div>
~~~

(install-version)=
## Eine bestimmte Version verwenden

~~~{raw} html
<p>Wähle die Version aus der <a href="https://github.com/markuskiller/vba-edit/releases">Versionsliste</a>. Prüfe nach der Installation die Versionsnummer mit <code>excel-vba --version</code>.</p>
~~~
