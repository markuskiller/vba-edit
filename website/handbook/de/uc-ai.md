# Makros mit einem KI-Assistenten bearbeiten

~~~{raw} html
<p class="who">Du möchtest beim Programmieren Unterstützung durch KI</p>
~~~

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
<p>Ein Agent kann auch ohne laufende Sitzung arbeiten und am Ende <code>import</code> ausführen. Der Exitcode verrät nicht, ob alle Dateien importiert wurden. Der Agent muss die Ausgabe auf <code data-fixed="">Failed to import</code> prüfen, bevor er Erfolg meldet.</p>
~~~
