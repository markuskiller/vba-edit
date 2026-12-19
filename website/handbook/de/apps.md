# Excel, Word, PowerPoint, Access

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

Die vier Werkzeuge funktionieren im Wesentlichen gleich. Die Tabelle zeigt dir, wo sie sich unterscheiden.

|  | Excel | Word | PowerPoint | Access |
| --- | --- | --- | --- | --- |
| Standard- und Klassenmodule | ja | ja | ja | ja |
| UserForms | ja | ja | ja | nicht vorhanden |
| Dokumentmodule | Arbeitsmappe, Tabellenblätter | ThisDocument | Folienmodule | Code von Formularen und Berichten: nur Export |
| `references`-Befehle | ja | ja | ja | nein |
| Dokument nach Synchronisation gespeichert | ja | ja | ja | Access speichert Module selbst |
| Zusätzliche Option | `--xlwings` |  |  |  |

(apps-excel)=
## Excel

~~~{raw} html
<p><code data-fixed="">ThisWorkbook</code> und jedes Tabellenblatt haben ein eigenes Modul. vba-edit exportiert jedes davon als <code data-fixed="">.cls</code>-Datei. Arbeitsmappen enthalten oft viele leere Blattmodule. Mit <code data-fixed="">--skip-empty</code> lässt du diese beim Export aus.</p>
~~~

~~~{raw} html
<p>Excel kann nicht zwei Arbeitsmappen mit demselben Dateinamen öffnen. Ist bereits eine Arbeitsmappe mit diesem Namen geöffnet, schlägt der Befehl mit <code data-fixed="">'NoneType' object has no attribute 'VBProject'</code> fehl. Schliesse die andere Arbeitsmappe.</p>
~~~

~~~{raw} html
<p><strong>Bearbeitung mit xlwings.</strong> vba-edit ist aus der VBA-Bearbeitungsfunktion von <a href="https://www.xlwings.org/">xlwings</a> entstanden. Mit <code data-fixed="">--xlwings</code> (kurz <code data-fixed="">-x</code>) kannst du den Befehl zum Vergleich oder als Ausweichlösung an xlwings übergeben. Dafür muss xlwings installiert sein. In diesem Modus übergibt vba-edit nur die Datei, den Ordner und <code data-fixed="">--verbose</code>. Header, die Rubberduck-Ordnerstruktur, Verweise und Konfigurationsdateien stehen nur im nativen Modus von vba-edit zur Verfügung.</p>
~~~

~~~{raw} html
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --xlwings</pre>
~~~

(apps-word)=
## Word

~~~{raw} html
<p>vba-edit exportiert <code data-fixed="">ThisDocument</code> als <code data-fixed="">.cls</code>-Datei. Word-Projekte verweisen oft auf Vorlagen wie <code data-fixed="">Normal</code> oder deine eigenen <code data-fixed="">.dotm</code>-Dateien. Diese Vorlagen erscheinen unter <a href="references.html">Verweise</a>. Für einen Verweis auf eine eigene Vorlage bietet sich eine gemeinsame Verweisdatei an.</p>
~~~

(apps-powerpoint)=
## PowerPoint

~~~{raw} html
<p>Ohne <code data-fixed="">--file</code> verwendet vba-edit die Präsentation im aktiven Fenster. Dazu muss eine Präsentation in einem Fenster geöffnet sein. Läuft gerade eine Bildschirmpräsentation, verwendet vba-edit diese Präsentation.</p>
~~~

~~~{raw} html
<p><code data-fixed="">powerpoint-vba export</code> schliesst die Präsentation in dieser Version nicht. Der Schliessvorgang schlägt fehl. Die Präsentation und ein von vba-edit gestartetes PowerPoint bleiben geöffnet. Schliesse beide selbst.</p>
~~~

(apps-access)=
## Access

~~~{raw} html
<ul>
<li><strong>Die Datenbank bleibt geöffnet.</strong> Schliesse sie selbst, wenn du mit der Bearbeitung fertig bist.</li>
<li><strong>Code von Formularen und Berichten: nur Export.</strong> Der Code steht in einem Modul namens <code data-fixed="">Form_&lt;name&gt;</code> oder <code data-fixed="">Report_&lt;name&gt;</code>. vba-edit exportiert es als <code data-fixed="">.cls</code>-Datei. In dieser Version behandeln <code>import</code> und <code>edit</code> diese Datei fälschlicherweise als Klassenmodul, lassen den Formularcode unverändert und legen ein zusätzliches Modul wie Class1 an. Bearbeite den Code in Access und exportiere ihn erneut. Das Formular mit seinen Steuerelementen und seinem Layout wird nicht exportiert.</li>
<li><strong>Speichern.</strong> Access speichert die Module einzeln. Nach dem Import eines Klassenmoduls kann Access beim nächsten Speichern nach einem Modulnamen fragen.</li>
<li><strong>Vertrauen.</strong> Access muss der Datenbank vertrauen; siehe <a href="trust.html">VBA-Zugriff erlauben</a>.</li>
<li><strong>Verweise.</strong> Die <code>references</code>-Befehle und <code data-fixed="">--with-references</code> funktionieren in dieser Version nicht mit Access.</li>
</ul>
~~~
