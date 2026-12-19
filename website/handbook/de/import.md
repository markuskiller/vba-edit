# import

<!-- setup -->

~~~{raw} html
<p>Dieser Befehl liest die Dateien im Ordner ein und aktualisiert das Dokument einmalig. Er ist das Gegenstück zu <code data-fixed="">export</code>. Verwende ihn, wenn du den Code ohne laufende Sitzung bearbeitet hast.</p>
~~~

~~~{raw} html
<div class="synopsis"><b>excel-vba import</b> [-f FILE] [--vba-directory DIR]
    [--rubberduck-folders] [--include PATTERN …] [--exclude PATTERN …]
    [--encoding ENC | --detect-encoding] [--with-references] [--skip-empty]
    [--conf FILE] [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<p>Für den Import brauchst du keine Header-Optionen. Der Befehl <code data-fixed="">import</code> sucht den Header zuerst in der jeweiligen Datei, dann in einer separaten <code data-fixed="">.header</code>-Datei. Findet er keinen, erstellt er einen minimalen Header.</p>
~~~

## So aktualisiert der Import die verschiedenen Modultypen

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Modul</th><th>Vorgehen beim Aktualisieren</th></tr></thead>
<tbody>
<tr><td>Standardmodul</td><td>vba-edit ersetzt den Code direkt im Modul. Für eine neue Datei legt es ein neues Modul an.</td></tr>
<tr><td>Klassenmodul</td><td>Bleibt der Header unverändert, ersetzt vba-edit den Code direkt im Modul. Nur bei einem geänderten Header oder bei Attributen von Klassenmitgliedern wie <code data-fixed="">VB_UserMemId</code> entfernt es das Modul und importiert es neu. <span class="badge new">0.6</span> Ist eine Klasse neu im Dokument, importiert vba-edit sie mitsamt dem Header, unabhängig davon, ob dieser in der Codedatei oder in einer <code data-fixed="">.header</code>-Datei steht.</td></tr>
<tr><td>UserForm</td><td>vba-edit importiert das gesamte Formular samt der zugehörigen <code data-fixed="">.frx</code>-Datei. Eine <code data-fixed="">.frm</code>-Datei ohne Header lehnt es ab. Das Formular im Dokument bleibt dabei unverändert. <span class="badge new">0.6</span></td></tr>
<tr><td>Dokumentmodul</td><td>vba-edit ersetzt den Code direkt im Modul. Diese Module gehören zum Dokument und lassen sich beim Import nicht neu anlegen.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Module, die im Dokument vorhanden sind, aber keine zugehörige Datei haben, bleiben unverändert. Der Befehl <code data-fixed="">import</code> löscht nichts.</p>
~~~

~~~{raw} html
<p><strong>Schlägt eine Aktualisierung fehl, stellt vba-edit den ursprünglichen Zustand des Moduls wieder her.</strong> Lässt sich der Code nicht ersetzen, erhält das Modul seinen bisherigen Code zurück. Muss vba-edit ein Klassenmodul oder eine UserForm vollständig ersetzen, erstellt es zuerst eine Kopie, bei Formularen inklusive Layout. Scheitert der Import der neuen Version, importiert vba-edit die Kopie und meldet den Fehler für die betroffene Datei. Das Original bleibt im Dokument erhalten.</p>
~~~

~~~{raw} html
<p class="muted">Bis einschliesslich 0.6.0a4 kann vba-edit nur das Ersetzen von Code rückgängig machen. Schlägt der erneute Import eines Klassenmoduls oder einer UserForm fehl, fehlt das Modul oder das Formular im Dokument, bis der Import der Datei gelingt. Die Datei selbst bleibt erhalten. Ausserdem legt vba-edit bis einschliesslich 0.6.0a4 eine neue Klasse mit separater <code data-fixed="">.header</code>-Datei zunächst mit den Standardattributen an. Attribute wie <code data-fixed="">VB_PredeclaredId</code> übernimmt es erst beim zweiten Import. Beide Probleme sind <a href="versions.html#after-a4">nach 0.6.0a4</a> behoben.</p>
~~~

## Ergebnis und Exitcode

~~~{raw} html
<div class="vba-marks"><span class="badge new">0.6</span></div>
~~~

~~~{raw} html
<p>Zum Schluss erscheint eine Zusammenfassung wie <code data-fixed="">Imported 4 of 5 VBA files; 1 failed: Broken.bas</code>. Wenn sich mindestens eine Datei nicht importieren liess, ist der Exitcode ungleich 0. Skripte und Programmieragenten können sich darauf verlassen. vba-edit speichert das Dokument und lässt es geöffnet.</p>
~~~

~~~{raw} html
<p>Mit einem <a href="filter.html">Modulfilter</a> importierst du nur ausgewählte Dateien.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import -f Budget.xlsm --vba-directory src --include "Rep*" Helpers.bas</pre>
~~~
