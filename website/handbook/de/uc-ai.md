# Makros mit einem KI-Assistenten bearbeiten

~~~{raw} html
<p class="who">Du möchtest beim Programmieren Unterstützung durch KI</p>
~~~

<!-- setup -->

Assistenten wie Copilot oder Claude arbeiten mit Dateien. Auf den VBA-Code in einem Office-Dokument können sie nicht direkt zugreifen. Nach dem Export liegt er als normaler Quellcode in einem Ordner.

~~~{raw} html
<ol>
<li>Starte im Terminal eine Bearbeitungssitzung und lass sie laufen.</li>
<li>Öffne den Ordner in deinem Editor und erlaube dem Assistenten, die Dateien darin zu lesen und zu ändern.</li>
<li>Sobald der Assistent eine Änderung speichert, übernimmt Office sie innerhalb weniger Augenblicke. Führe das Makro aus, prüfe das Ergebnis und beschreibe dem Assistenten, was du beobachtet hast.</li>
</ol>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --in-file-headers</pre>
~~~

Mit ein paar Hinweisen hilfst du dem Assistenten, typische Fehler zu vermeiden. Übernimm zum Beispiel den folgenden Text in die Datei mit den Anweisungen für deinen Assistenten.

~~~{raw} html
<div class="codebox" data-label="Hinweise für den Assistenten">
<pre data-copy="">Dieser Ordner enthält VBA-Module, die mit vba-edit aus Budget.xlsm exportiert wurden.
- Behalte die Codierung Windows-1252 und die CRLF-Zeilenenden bei.
- Ändere den Header am Dateianfang (VERSION, BEGIN...END, Attribute-Zeilen)
  nur auf ausdrücklichen Wunsch.
- Erstelle oder bearbeite nie .frx-Dateien. Ändere UserForm-Code nur in der .frm-Datei.
- Wenn du eine Datei löschst, löschst du auch das Modul in der <span data-app-noun="">Excel-Datei</span>.
  Lösche keine Dateien, um «aufzuräumen».
- Eine Bearbeitungssitzung läuft. Jedes Speichern aktualisiert die <span data-app-noun="">Excel-Datei</span>.</pre>
</div>
~~~

~~~{raw} html
<p>Arbeitet ein Agent ohne laufende Sitzung, eignet sich <code data-fixed="">import</code> besser. Der Befehl meldet, wie viele Dateien er importiert hat. Schlägt der Import einer Datei fehl, gibt er einen Exit-Code ungleich null zurück <span class="badge new">0.6</span>. Der Agent kann diesen Code prüfen, bevor er Erfolg meldet.</p>
~~~
