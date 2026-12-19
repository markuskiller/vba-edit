# Installation

<!-- setup -->

~~~{raw} html
<p><strong>Voraussetzungen.</strong> Du brauchst Windows und die Desktopversion der Office-Anwendung, mit der du arbeiten möchtest. Wenn du vba-edit über Python ausführst, brauchst du für Version 0.6.0 mindestens Python 3.11. Version 0.5.1 läuft auch mit Python 3.10.</p>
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

(install-version)=
## Genau Version 0.6.0 verwenden

Wenn du auch nach dem Erscheinen einer neueren Version mit der hier beschriebenen Version arbeiten möchtest, gib die Versionsnummer im Befehl an.

~~~{raw} html
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>uvx --from vba-edit==0.6.0 excel-vba --version</pre>
~~~

~~~{raw} html
<p>In einer virtuellen Umgebung verwendest du <code data-fixed="">uv pip install vba-edit==0.6.0</code> oder <code data-fixed="">pip install vba-edit==0.6.0</code>. Die eigenständigen Programme findest du unter <strong>Assets</strong> auf der <a href="https://github.com/markuskiller/vba-edit/releases/tag/v0.6.0">Seite zur Version 0.6.0</a>.</p>
~~~
