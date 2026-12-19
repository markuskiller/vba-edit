# Bekannte Probleme in 0.5.1

Diese Probleme betreffen diese Version. Sie sind in den jeweiligen Kapiteln näher beschrieben. Prüfe deinen Arbeitsablauf anhand dieser Liste.

| Problem | Empfehlung für 0.5.1 |
| --- | --- |
| `export` schliesst ein bereits geöffnetes Dokument ohne Speichern | Vorher speichern oder `--keep-open` verwenden. <a href="document.html">Details</a> |
| UserForm ohne Header in der Datei wird beim Import durch leeres Formular ersetzt | Mit `--in-file-headers` exportieren. <a href="import.html">Details</a> |
| Separate .header-Dateien werden beim Import nicht gelesen; Klassenattribute gehen verloren | Mit `--in-file-headers` exportieren. <a href="headers.html">Details</a> |
| Fehlgeschlagener Import kann Modul leeren, entfernen oder ein zusätzliches Modul erzeugen | Sicherung behalten, Ursache beheben, erneut importieren. <a href="import.html">Details</a> |
| Export und Import liefern Exitcode 0 trotz Modulfehlern | Ausgabe prüfen. <a href="export.html#export-result">Details</a> |
| `check` überschreibt oder löscht test.xlsm (.docm, .pptm, .accdb) im aktuellen Ordner und schliesst die Anwendung | Anwendung schliessen und leeren Ordner verwenden. <a href="check.html">Details</a> |
| `references -f` schliesst ein geöffnetes Dokument ohne Speichern | Dokument vorher speichern oder schliessen. <a href="references.html">Details</a> |
| `--with-references` verarbeitet bei Export und Import keine Verweise | Separate references-Befehle verwenden. <a href="references.html#with-references">Details</a> |
| `--encoding` konvertiert nicht, `--detect-encoding` erkennt nicht | Standard-Codepage verwenden. <a href="encoding.html">Details</a> |
| Nicht lesbare Konfigurationsdatei stoppt den Befehl nicht | Neue Konfiguration mit references list testen. <a href="config.html">Details</a> |
| Rubberduck: UserForms in Ordnern werden unzuverlässig importiert; edit überschreibt beim Start Dateien in Unterordnern | Keine Ordnerannotation bei UserForms; zuerst import, dann edit. <a href="folders.html">Details</a> |
| Access: Formular- und Berichtscode nur exportierbar; Verweise funktionieren nicht | Code in Access bearbeiten und exportieren. <a href="apps.html#apps-access">Details</a> |
| PowerPoint-Export lässt Präsentation offen | Präsentation selbst schliessen. <a href="apps.html#apps-powerpoint">Details</a> |
