# edit

<!-- setup -->

Diesen Befehl wirst du am häufigsten verwenden. Er exportiert den Code, läuft dann weiter und überträgt jede Datei, die du speicherst, ins Dokument.

~~~{raw} html
<div class="synopsis"><b>excel-vba edit</b> [-f FILE] [--vba-directory DIR]
    [--save-headers | --in-file-headers] [--save-metadata]
    [--rubberduck-folders] [--include PATTERN …] [--exclude PATTERN …]
    [--encoding ENC | --detect-encoding] [--with-references]
    [--bidirectional [--sync-resolve {office,files} --sync-component NAME]]
    [--open-folder] [--force-overwrite] [--conf FILE]
    [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<div class="term" data-cast="edit">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">Eine vollständige Sitzung mit edit</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src</pre>
</div>
~~~

## Ablauf Schritt für Schritt

~~~{raw} html
<ol>
<li><strong>Starten.</strong> Bei unveränderten Header-Einstellungen exportiert vba-edit nur Module, für die noch keine Datei existiert. Bestätigst du einen <a href="safety.html">Wechsel des Header-Modus</a>, kann vba-edit vorhandene Dateien überschreiben. Sind deine Dateien neuer als das Dokument, führe vor dem Start einmal <a href="import.html"><code data-fixed="">import</code></a> aus.</li>
<li><strong>Überwachen.</strong> vba-edit überwacht den Ordner auf Änderungen an Dateien mit den Endungen <code data-fixed="">.bas</code>, <code data-fixed="">.cls</code> und <code data-fixed="">.frm</code>. Mit <a href="folders.html"><code data-fixed="">--rubberduck-folders</code></a> schliesst es auch die Unterordner ein.</li>
<li><strong>Speichern.</strong> Sobald du eine Datei speicherst, aktualisiert vba-edit das zugehörige Modul. Aus einer neuen Datei wird ein neues Modul. Excel, Word und PowerPoint speichern das ganze Dokument samt allen anderen offenen Änderungen. Access speichert die Module einzeln.</li>
<li><strong>Beenden.</strong> Mit <kbd>Ctrl</kbd>+<kbd>C</kbd> beendest du die Sitzung. Das Dokument bleibt geöffnet.</li>
</ol>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Drei wichtige Hinweise</p>
<ul>
<li><strong>Wenn du eine Datei löschst, löschst du auch das zugehörige Modul</strong> im VBA-Projekt. Dokumentmodule wie <code data-fixed="">ThisWorkbook</code> lassen sich nicht löschen und bleiben erhalten. Beende die Sitzung, bevor du in Git den Branch wechselst.</li>
<li><strong>Änderungen im VBA-Editor gelangen nicht automatisch zurück</strong> in deine Dateien. Übernimm sie mit <code data-fixed="">export</code> oder verwende <a href="bidirectional.html"><code data-fixed="">--bidirectional</code></a>.</li>
<li><strong>Wenn du das Dokument schliesst, endet die Sitzung.</strong> Änderungen, die du danach speicherst, bleiben in deinen Dateien erhalten. Beim Start einer neuen Sitzung übernimmt vba-edit sie aber nicht automatisch ins Dokument (Schritt 1). Führe zuerst einmal <code data-fixed="">import</code> aus und starte dann <code data-fixed="">edit</code> erneut.</li>
</ul>
</div>
~~~

~~~{raw} html
<p>Eine Änderung an einer <code data-fixed="">.header</code>-Datei allein löst keine Synchronisierung aus. Speichere auch die zugehörige Codedatei, damit vba-edit das gesamte Modul überträgt.</p>
~~~

~~~{raw} html
<p>Zwei Optionen stehen dir nur bei anderen Befehlen zur Verfügung. <code data-fixed="">--skip-empty</code> funktioniert mit export und import, <code data-fixed="">--keep-open</code> nur mit export.</p>
~~~
