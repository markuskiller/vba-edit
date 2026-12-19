# Übersicht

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

Mit vba-edit überträgst du unter Windows VBA-Code zwischen einer Office-Datei und einem Ordner mit Textdateien. Dazu verwendest du die Befehlszeile. Für jede Office-Anwendung gibt es ein eigenes Werkzeug. Alle funktionieren gleich.

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Werkzeug</th><th>Anwendung</th><th>Typische Dateiformate</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">excel-vba</code></td><td>Excel</td><td><code data-fixed="">.xlsm</code> <code data-fixed="">.xlsb</code> <code data-fixed="">.xls</code></td></tr>
<tr><td><code data-fixed="">word-vba</code></td><td>Word</td><td><code data-fixed="">.docm</code></td></tr>
<tr><td><code data-fixed="">powerpoint-vba</code></td><td>PowerPoint</td><td><code data-fixed="">.pptm</code></td></tr>
<tr><td><code data-fixed="">access-vba</code></td><td>Access</td><td><code data-fixed="">.accdb</code> <code data-fixed="">.mdb</code></td></tr>
</tbody>
</table></div>
~~~

Alle vier Werkzeuge bieten dieselben sechs Befehle.

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Befehl</th><th>Funktion</th></tr></thead>
<tbody>
<tr><td><a href="edit.html"><code data-fixed="">edit</code></a></td><td>Exportiert den Code und überwacht danach den Ordner. Bis du den Befehl beendest, überträgt er jede gespeicherte Änderung nach Office.</td></tr>
<tr><td><a href="export.html"><code data-fixed="">export</code></a></td><td>Schreibt alle Module einmalig in Dateien.</td></tr>
<tr><td><a href="import.html"><code data-fixed="">import</code></a></td><td>Liest die Dateien ein und aktualisiert die Module im Dokument einmalig.</td></tr>
<tr><td><a href="check.html"><code data-fixed="">check</code></a></td><td>Prüft, ob Office anderen Programmen den Zugriff auf das VBA-Projekt erlaubt.</td></tr>
<tr><td><a href="config-gen.html"><code data-fixed="">config-gen</code></a></td><td>Öffnet ein Fenster, in dem du eine Konfigurationsdatei erstellen kannst.</td></tr>
<tr><td><a href="references.html"><code data-fixed="">references</code></a></td><td>Listet Bibliotheksverweise auf, prüft sie, exportiert sie und stellt sie wieder her.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Mit <code>excel-vba &lt;command&gt; --help</code> rufst du die Hilfe zum jeweiligen Befehl auf.</p>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Betaversion</p>
<p>vba-edit ändert deine Office-Dateien direkt. Lege Sicherungskopien wichtiger Dateien an und nimm den exportierten Code in die Versionsverwaltung auf. Wenn du in Office das Layout eines Formulars oder die Eigenschaften eines Moduls änderst, führe <code data-fixed="">export</code> erneut aus.</p>
</div>
~~~
