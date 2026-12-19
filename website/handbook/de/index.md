# VBA im eigenen Editor bearbeiten

Speichere deine Office-Makros als Textdateien. Sobald du eine Änderung im Editor speicherst, siehst du sie in Office und kannst sie in Git überprüfen.

<div class="vba-actions"><a href="quickstart.html">In fünf Minuten loslegen <span aria-hidden="true">→</span></a><a href="overview.html">Zum Überblick</a></div>

## Einen Befehl ausprobieren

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

<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src</pre>

Führe den Befehl im Ordner mit einer **Kopie** deiner <span data-app-noun>Excel-Datei</span> aus. Der [Befehl edit](edit.md) exportiert die Module nach `src` und überwacht den Ordner auf Änderungen. Mit **Ctrl+C** beendest du die Sitzung.

## Eine Sitzung mit Excel

~~~{raw} html
<div class="term">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Beispiel einer Sitzung mit excel-vba edit</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src
NOTE: Deleting a VBA module file will also delete it in the VBA editor!
Exported: ThisWorkbook
Exported: Sheet1
Exported: Reporting
Exported: Helpers
Exported: Invoice
Watching for changes in C:\Projects\budget\src...
Processing changes in Reporting.bas
Successfully processed: Reporting.bas</pre>
</div>
~~~

## Nächste Schritte

- [Verwalte deinen Code mit Git](uc-git.md) und prüfe die Änderungen vor jedem Commit.
- [Richte deinen Editor ein](editor-setup.md), damit er die exportierten Dateien richtig einliest.
- [Erstelle eine Konfigurationsdatei](config.md) für Optionen, die du bei jedem Aufruf verwendest.

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Einstieg

quickstart
overview
install
trust
editor-setup
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Grundlagen

files
Dokumentauswahl <document>
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Befehle

edit
export
import
check
config-gen
references
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Optionen im Detail

headers
folders
encoding
safety
output
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Konfiguration

config
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Office-Anwendungen

apps
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Praxisbeispiele

Versionsverwaltung <uc-git>
KI-Assistenten <uc-ai>
Einrichtung im Team <uc-team>
Offline-Überarbeitung <uc-refactor>
Access-Datenbanken <uc-access>
uc-auto
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Nachschlagen

troubleshooting
limits
known-problems
versions
help
~~~
