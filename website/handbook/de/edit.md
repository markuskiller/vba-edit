# edit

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

Diesen Befehl wirst du am häufigsten verwenden. Er exportiert den Code, läuft dann weiter und überträgt jede Datei, die du speicherst, ins Dokument.

~~~{raw} html
<div class="synopsis"><b>excel-vba edit</b> [-f FILE] [--vba-directory DIR]
    [--save-headers | --in-file-headers] [--save-metadata]
    [--rubberduck-folders] [--encoding ENC | --detect-encoding]
    [--with-references] [--open-folder] [--force-overwrite] [--conf FILE]
    [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

## Ablauf Schritt für Schritt

~~~{raw} html
<ol>
<li><strong>Starten.</strong> vba-edit exportiert alle Module, für die noch keine Datei existiert. Bereits vorhandene Dateien bleiben unverändert. Ihr Inhalt wird beim Start auch nicht in Office übernommen. Sind deine Dateien neuer als das Dokument, führe vor dem Start einmal <code data-fixed="">import</code> aus. Ausnahme: Mit <code data-fixed="">--rubberduck-folders</code> exportiert vba-edit beim Start alle Module in Unterordnern erneut und überschreibt damit die zugehörigen Dateien.</li>
<li><strong>Überwachen.</strong> vba-edit überwacht den Ordner auf Änderungen an Dateien mit den Endungen <code data-fixed="">.bas</code>, <code data-fixed="">.cls</code> und <code data-fixed="">.frm</code>. Mit <a href="folders.html"><code data-fixed="">--rubberduck-folders</code></a> schliesst es auch die Unterordner ein.</li>
<li><strong>Speichern.</strong> Sobald du eine Datei speicherst, aktualisiert vba-edit das zugehörige Modul im Dokument und speichert das Dokument. Aus einer neuen Datei wird ein neues Modul.</li>
<li><strong>Beenden.</strong> Mit <kbd>Ctrl</kbd>+<kbd>C</kbd> beendest du die Sitzung. Das Dokument bleibt geöffnet.</li>
</ol>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Drei wichtige Hinweise</p>
<ul>
<li><strong>Wenn du eine Datei löschst, löschst du auch das zugehörige Modul</strong> im VBA-Projekt. Dokumentmodule wie <code data-fixed="">ThisWorkbook</code> lassen sich nicht löschen und bleiben erhalten.</li>
<li><strong>Änderungen im VBA-Editor gelangen nicht automatisch zurück</strong> in deine Dateien. Übernimm sie mit <code data-fixed="">export</code>.</li>
<li><strong>Wenn du das Dokument schliesst, endet die Sitzung.</strong> Änderungen, die du danach speicherst, bleiben in deinen Dateien erhalten. Beim Start einer neuen Sitzung übernimmt vba-edit sie aber nicht automatisch ins Dokument (Schritt 1). Führe zuerst einmal <code data-fixed="">import</code> aus und starte dann <code data-fixed="">edit</code> erneut.</li>
</ul>
</div>
~~~

~~~{raw} html
<p>Was beim Speichern eines Klassenmoduls oder einer UserForm geschieht, hängt davon ab, wo der Header steht. Lies <a href="import.html">wie der Import die verschiedenen Module verarbeitet</a>. <code data-fixed="">.header</code>-Dateien werden weder überwacht noch gelesen.</p>
~~~

~~~{raw} html
<p>Zwei Optionen stehen dir nur bei anderen Befehlen zur Verfügung. <code data-fixed="">--skip-empty</code> funktioniert mit export und import, <code data-fixed="">--keep-open</code> nur mit export.</p>
~~~
