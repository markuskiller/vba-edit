# import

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
<p>Dieser Befehl liest die Dateien im Ordner ein und aktualisiert das Dokument einmalig. Er ist das Gegenstück zu <code data-fixed="">export</code>. Verwende ihn, wenn du den Code ohne laufende Sitzung bearbeitet hast.</p>
~~~

~~~{raw} html
<div class="synopsis"><b>excel-vba import</b> [-f FILE] [--vba-directory DIR]
    [--rubberduck-folders] [--encoding ENC | --detect-encoding]
    [--with-references] [--skip-empty]
    [--conf FILE] [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<p>Für den Import gibt es keine Header-Optionen. <code>import</code> sucht den Header am Anfang der jeweiligen Datei. Separate <code data-fixed="">.header</code>-Dateien werden in dieser Version nicht gelesen; eine Datei ohne eigenen Header wird deshalb als reiner Code importiert.</p>
~~~

## So aktualisiert der Import die verschiedenen Modultypen

| Modul | Header in der Datei (`--in-file-headers`) | Kein Header in der Datei |
| --- | --- | --- |
| Standardmodul | Code wird direkt ersetzt; neue Datei erzeugt ein neues Modul. | Code wird direkt ersetzt; neue Datei erzeugt ein neues Modul. |
| Klassenmodul | Wird entfernt und mit allen Attributen erneut importiert. | Wird entfernt und mit Standardattributen neu erstellt. Einstellungen wie `VB_PredeclaredId` gehen verloren. |
| UserForm | Wird entfernt und mitsamt `.frx` erneut importiert. | Wird durch ein leeres Formular ersetzt; das Layout geht verloren. |
| Dokumentmodul | Code wird direkt ersetzt. Dokumentmodule lassen sich nicht neu importieren. | Code wird direkt ersetzt. Dokumentmodule lassen sich nicht neu importieren. |

~~~{raw} html
<div class="callout warn"><p class="callout-title">UserForms nur mit Header in der Datei importieren</p><p>Eine mit <code data-fixed="">--save-headers</code> exportierte <code data-fixed="">.frm</code>-Datei hat keinen eigenen Header. Beim Import oder beim Speichern während einer Sitzung wird das Formular durch ein leeres Formular ersetzt, obwohl der Befehl Erfolg meldet. Exportiere Projekte mit UserForms mit <code data-fixed="">--in-file-headers</code>. Das gilt auch für Klassenmodule, deren Attribute wichtig sind.</p></div>
~~~

~~~{raw} html
<p>Module, die im Dokument vorhanden sind, aber keine zugehörige Datei haben, bleiben unverändert. <code>import</code> löscht keine Module. Dieselben Regeln gelten für jede Datei, die du während einer Bearbeitungssitzung speicherst.</p>
~~~

~~~{raw} html
<p>Eine fehlgeschlagene Aktualisierung wird nicht rückgängig gemacht. Bricht das Ersetzen des Codes mittendrin ab, kann ein leeres Modul zurückbleiben. Scheitert der erneute Import eines Klassenmoduls oder einer UserForm, fehlt es anschliessend im Dokument; stattdessen kann ein zusätzliches <code data-fixed="">Class1</code>, <code data-fixed="">Module1</code> oder <code data-fixed="">UserForm1</code> entstehen. Die Dateien enthalten weiterhin den Code. Behebe die Ursache, entferne das zusätzliche Modul im VBA-Editor und importiere erneut. Bewahre eine Sicherungskopie des Dokuments auf.</p>
~~~

~~~{raw} html
<p>In Access lässt sich der Code von Formularen und Berichten <a href="apps.html#apps-access">in dieser Version nicht importieren</a>.</p>
~~~

## Ergebnis und Exitcode

~~~{raw} html
<p>Der Befehl listet die gefundenen Dateien auf und meldet die Verarbeitung jeder Datei. Kann eine Datei nicht importiert werden, protokolliert vba-edit <code data-fixed="">Failed to import …</code> und fährt fort. Der Exitcode bleibt in beiden Fällen 0; prüfe daher die Ausgabe. Eine abschliessende Zusammenfassung gibt es nicht. Das Dokument wird gespeichert und bleibt geöffnet.</p>
~~~
