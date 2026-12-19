# Hilfe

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

~~~{raw} html
<ul>
<li><strong>Integrierte Hilfe.</strong> Mit <code>excel-vba --help</code> und <code>excel-vba &lt;command&gt; --help</code> siehst du alle Optionen der installierten Version.</li>
<li><strong>Fragen, Fehler und Ideen.</strong> Eröffne ein <a href="https://github.com/markuskiller/vba-edit/issues">Issue auf GitHub</a>. Ein Protokoll mit <code data-fixed="">--verbose --logfile</code> hilft, den Fehler nachzuvollziehen.</li>
<li><strong>Quellcode und Versionen.</strong> Du findest sie auf <a href="https://github.com/markuskiller/vba-edit">GitHub</a> und <a href="https://pypi.org/project/vba-edit/">PyPI</a>.</li>
</ul>
~~~

vba-edit steht unter der BSD-3-Klausel-Lizenz. Die Idee wurde zuerst in xlwings für Excel umgesetzt. Seit Version 0.4.0 hat @onderhold viel zum Projekt beigetragen.
