# Installation

<!-- setup -->

~~~{raw} html
<p><strong>Voraussetzungen.</strong> Du brauchst Windows und die Desktopversion der Office-Anwendung, mit der du arbeiten möchtest. Wenn du vba-edit über Python ausführst, brauchst du für Version 0.6.0 mindestens Python 3.11. Die stabile Version 0.5.1 läuft auch mit Python 3.10.</p>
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
<p>Öffne ein Terminal im Ordner mit den heruntergeladenen Dateien. Stelle dem Dateinamen <code data-fixed="">.\</code> voran, damit PowerShell das Programm aus dem aktuellen Ordner startet. Möchtest du die Programme aus jedem Ordner aufrufen können, füge den Installationsordner zu <code data-fixed="">PATH</code> hinzu und lasse <code data-fixed="">.\</code> weg.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>.\excel-vba.exe --version</pre>
<p>Die Programme sind nicht digital signiert. Windows SmartScreen und manche Antivirenprogramme warnen vor unsignierten Programmen. Die <a href="https://github.com/markuskiller/vba-edit/blob/main/SECURITY_VERIFICATION.md">Anleitung zur Überprüfung</a> zeigt dir, wie du die veröffentlichten SHA-256-Prüfsummen und Build-Bescheinigungen prüfst. Hintergründe findest du in <a href="https://github.com/markuskiller/vba-edit/issues/24">Issue 24</a>.</p>
</div>
</div>
~~~

(install-prerelease)=
## Vorabversion von 0.6.0 installieren

~~~{raw} html
<p>Die in diesem Handbuch mit <span class="badge new">0.6</span> gekennzeichneten Funktionen gibt es in der Vorabversion 0.6.0a4. In der stabilen Version 0.5.1 fehlen sie noch. Vorabversionen erscheinen auf TestPyPI, die ausführbaren Dateien auf GitHub. Um die Vorabversion zu erhalten, musst du sie ausdrücklich auswählen. Wie das geht, hängt davon ab, wie du vba-edit startest.</p>
~~~

~~~{raw} html
<div class="tabs">
<div aria-label="Möglichkeiten zum Bezug der Vorabversion" class="tablist" role="tablist">
<button type="button">pip</button>
<button type="button">uv</button>
<button type="button">uvx</button>
<button type="button">Windows .exe</button>
</div>
<div class="tabpanel">
<p>Gib die Versionsnummer an und lege TestPyPI als ersten Paketindex fest.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>pip install -i https://test.pypi.org/simple/ --extra-index-url https://pypi.org/simple/ vba-edit==0.6.0a4</pre>
</div>
<div class="tabpanel">
<p>So installierst du die Vorabversion in einer von uv verwalteten Umgebung. Du brauchst eine zusätzliche Option, weil auf TestPyPI einige Platzhalterpakete dieselben Namen tragen wie benötigte Pakete.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>uv pip install vba-edit==0.6.0a4 --index https://test.pypi.org/simple/ --default-index https://pypi.org/simple/ --index-strategy unsafe-best-match</pre>
</div>
<div class="tabpanel">
<p>Zum Starten ohne Installation gibst du mit <code data-fixed="">--from</code> das Paket und die Version an. Führe beide Paketindizes auf. Am Schluss folgen das Werkzeug und seine Argumente.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>uvx --from vba-edit==0.6.0a4 --index https://test.pypi.org/simple/ --default-index https://pypi.org/simple/ --index-strategy unsafe-best-match excel-vba --version</pre>
</div>
<div class="tabpanel">
<p>Öffne die <a href="https://github.com/markuskiller/vba-edit/releases">Release-Seite</a> und suche den Eintrag mit der Kennzeichnung <em>Pre-release</em>. Unter <strong>Assets</strong> findest du die vier ausführbaren Dateien. Der Link zur <em>neuesten Version</em> weiter oben führt immer zur stabilen Version.</p>
</div>
</div>
~~~

~~~{raw} html
<p>Bei allen Varianten sollte <code>excel-vba --version</code> anschliessend die Versionsnummer <code data-fixed="">0.6.0a4</code> anzeigen.</p>
~~~
