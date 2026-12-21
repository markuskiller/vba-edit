# Fehler beheben

<!-- setup -->

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Meldung oder Problem</th><th>So gehst du vor</th></tr></thead>
<tbody>
<tr><td><em>Cannot access VBA project</em> oder eine Meldung zu «Trust access»</td><td>Erlaube den <a href="trust.html">Zugriff auf das VBA-Projekt</a> und führe dann <code>excel-vba check</code> aus.</td></tr>
<tr><td><em>No active … document found</em></td><td>Öffne zuerst das Dokument oder gib es mit <code data-fixed="">--file</code> an.</td></tr>
<tr><td>Gespeicherte Änderungen erscheinen nicht in Office</td><td>Läuft die Bearbeitungssitzung noch? Hast du die Datei im überwachten Ordner gespeichert? Wenn du Unterordner verwendest, starte die Sitzung mit <code data-fixed="">--rubberduck-folders</code>. Falls du das Dokument geschlossen hast, übernimm die inzwischen gespeicherten Änderungen mit <code data-fixed="">import</code> und starte dann die Sitzung neu.</td></tr>
<tr><td><em>UserForms require their full header information.</em></td><td>Ergänze den Befehl um <code data-fixed="">--in-file-headers</code> oder <code data-fixed="">--save-headers</code>. Einzelheiten findest du unter <a href="headers.html">Header und UserForms</a>.</td></tr>
<tr><td>Der Import einer <code data-fixed="">.frm</code>-Datei scheitert, weil der Header fehlt</td><td>Exportiere das Formular erneut mit einer Header-Option. Das Formular im Dokument ist unverändert geblieben.</td></tr>
<tr><td>Umlaute, Akzente oder Symbole werden falsch dargestellt</td><td>Dein Editor und vba-edit verwenden unterschiedliche Zeichencodierungen. Stelle in deinem <a href="editor-setup.html">Editor</a> dieselbe Codepage ein wie in vba-edit oder gib mit <code data-fixed="">--encoding</code> die passende Codierung an.</td></tr>
<tr><td><em>File extension mismatch</em></td><td>Die Datei gehört zu einer anderen Anwendung. Verwende das in der Meldung genannte Werkzeug.</td></tr>
<tr><td>Excel meldet <em>… cannot open a second one with the same name</em>, in Version 0.6.0a4 <em>'NoneType' object has no attribute 'VBProject'</em></td><td>Excel kann nicht zwei Arbeitsmappen mit demselben Dateinamen gleichzeitig öffnen. Schliesse die andere Arbeitsmappe.</td></tr>
<tr><td><em>Unexpected error: 'charmap' codec can't encode character</em> bei einer Pipe oder einer Ausgabeumleitung</td><td>Bis einschliesslich 0.6.0a4 konnte diese Meldung auftreten, wenn die umgeleitete Ausgabe ein Symbol wie ✓ nicht darstellen konnte. Der Befehl selbst ist meist schon ausgeführt. Wenn du das Python-Paket verwendest, setze vor dem Aufruf <code data-fixed="">$env:PYTHONIOENCODING = "utf-8"</code>.</td></tr>
<tr><td><em>Error loading configuration file</em></td><td>Prüfe den Pfad und die TOML-Syntax. Gib mindestens eine Option unter <code data-fixed="">[general]</code> oder <code data-fixed="">[references]</code> an. Vergleiche Tabellennamen, Schlüssel und Werttypen mit den <a href="config.html">Konfigurationstabellen</a>.</td></tr>
<tr><td><em>Office reports a URL for an open document</em></td><td>Die lokale Kopie ist nicht eindeutig zugeordnet. Speichere und schliesse das Dokument. Wiederhole den Befehl mit <code data-fixed="">--file</code> und dem lokalen Pfad.</td></tr>
<tr><td><em>Office reports a cloud URL for the active document</em></td><td>Für Export und Import von Verweisen gib mit <code data-fixed="">--refs-file</code> einen lokalen TOML-Pfad an. Für Quelldateien oder Platzhalter speichere und schliesse das Dokument und gib den lokalen Pfad mit <code data-fixed="">--file</code> an.</td></tr>
<tr><td><em>… VBA components could not be exported</em></td><td>Der Export ist für die genannten Module fehlgeschlagen. Alle anderen hat vba-edit geschrieben. In den Zeilen über der Meldung findest du für jedes Modul den Grund. Mehr dazu unter <a href="export.html#export-result">Ergebnis und Exit-Code</a>.</td></tr>
<tr><td><em>… contains a character the VBA editor cannot store in its code page</em></td><td>Das Modul enthält ein Zeichen, das in der Windows-Codepage fehlt. Office kann es deshalb nicht speichern. Ersetze es, in einer Zeichenfolge zum Beispiel durch <code data-fixed="">ChrW()</code>. Mehr dazu unter <a href="encoding.html">Zeichencodierung</a>.</td></tr>
<tr><td>Bei bidirektionaler Synchronisierung erscheint <em>PAUSED …</em></td><td>Auf beiden Seiten gab es Änderungen oder jemand hat etwas gelöscht, umbenannt oder verschoben. Vergleiche die gespeicherten Versionen und lies nach, <a href="bidirectional.html#paused">wie du die Sitzung fortsetzt</a>. Nur bei einem reinen Codekonflikt genügt <code data-fixed="">--sync-resolve</code> allein.</td></tr>
<tr><td>Bei bidirektionaler Synchronisierung erscheint <em>Cannot reuse … state.json</em></td><td>Die Optionen für Codierung, Header oder Ordner haben sich seit der letzten Sitzung geändert. Starte die Sitzung mit den ursprünglichen Optionen neu oder <a href="bidirectional.html#reset-state">setze den Sitzungsstatus zurück</a>, um die neuen Optionen zu verwenden.</td></tr>
<tr><td><code data-fixed="">access-vba references …</code> endet mit <em>Reference error</em></td><td>Die Befehle für Verweise unterstützen Access erst in Versionen <a href="versions.html#after-a4">nach 0.6.0a4</a>.</td></tr>
<tr><td>Windows blockiert die <code data-fixed="">.exe</code>-Datei oder zeigt eine Warnung an</td><td>Die ausführbaren Dateien sind nicht signiert. Vergleiche die Prüfsumme gemäss der <a href="https://github.com/markuskiller/vba-edit/blob/main/SECURITY_VERIFICATION.md">Anleitung zur Überprüfung</a> oder verwende das Python-Paket.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Wenn die Ursache unklar bleibt, führe den Befehl erneut mit <code data-fixed="">--verbose --logfile</code> aus und lies das Protokoll in <code data-fixed="">vba_edit.log</code>. Hänge die Datei an, wenn du ein Issue eröffnest.</p>
~~~
