# Fehler beheben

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

| Meldung oder Problem | So gehst du vor |
| --- | --- |
| `Cannot access VBA project` oder Trust-Access-Meldung | <a href="trust.html">Erlaube den Zugriff</a> und führe `excel-vba check` aus. |
| `No active … document found` | Öffne zuerst das Dokument oder gib es mit `--file` an. |
| Gespeicherte Änderungen gelangen nicht nach Office | Läuft edit noch? Speichere im überwachten Ordner; für Unterordner benötigst du `--rubberduck-folders`. Wurde das Dokument geschlossen, führe erst import aus und starte edit erneut. |
| `Found UserForm files … but preferred header option is not enabled` | Ergänze `--in-file-headers` oder `--save-headers`; siehe <a href="headers.html">Header</a>. |
| UserForm nach Import oder Speichern leer | Die .frm hatte keinen Header. Stelle das Dokument aus einer Sicherung mit intaktem Formular wieder her und exportiere mit `--in-file-headers`; siehe <a href="import.html">Import</a>. |
| Zusätzliches Class1, Module1 oder UserForm1 | Ein Import ist fehlgeschlagen oder ein Access-Form_-Modul wurde importiert. Entferne das zusätzliche Modul; siehe <a href="import.html">Import</a> und <a href="apps.html#apps-access">Access</a>. |
| Umlaute und Symbole werden falsch dargestellt | Stelle im Editor dieselbe Codepage ein wie in vba-edit und belasse `--encoding` auf dem Standardwert. |
| `File extension mismatch` | Verwende das zur Dateiendung passende Werkzeug. |
| Excel: `'NoneType' object has no attribute 'VBProject'` | Schliesse die andere Arbeitsmappe mit demselben Dateinamen. |
| `Unexpected error: 'charmap' codec can't encode character` bei Ausgabeumleitung | Die Ausgabe enthält ein nicht darstellbares Zeichen; meist wurde der Befehl bereits ausgeführt. Beim Python-Paket: Setze vorher `$env:PYTHONIOENCODING = "utf-8"`. |
| `Error loading configuration file` | Die mit --conf angegebene Datei fehlt oder ist ungültig. Der Befehl wurde mit Standardeinstellungen ausgeführt. Prüfe das Ergebnis, korrigiere die Datei und wiederhole den Befehl; siehe <a href="config.html">Konfiguration</a>. |
| `Failed to export component …` | Das genannte Modul wurde nicht geschrieben. Bei abweichender --encoding-Einstellung können Nicht-ASCII-Zeichen die Ursache sein; siehe <a href="encoding.html">Kodierung</a>. |
| `access-vba references …` endet mit Fehler | Verweise werden in dieser Version in Access nicht unterstützt. |
| Windows blockiert die .exe | Die Programme sind nicht signiert. Prüfe die Prüfsumme anhand der [Anleitung](https://github.com/markuskiller/vba-edit/blob/v0.5.1/SECURITY_VERIFICATION.md) oder verwende das Python-Paket. |

~~~{raw} html
<p>Wenn die Ursache unklar bleibt, führe den Befehl erneut mit <code data-fixed="">--verbose --logfile</code> aus und lies das Protokoll in <code data-fixed="">vba_edit.log</code>. Hänge die Datei an, wenn du ein Issue eröffnest.</p>
~~~
