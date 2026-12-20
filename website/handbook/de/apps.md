# Excel, Word, PowerPoint, Access

<!-- setup -->

Die vier Werkzeuge funktionieren im Wesentlichen gleich. Die Tabelle zeigt dir, wo sie sich unterscheiden.

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th></th><th>Excel</th><th>Word</th><th>PowerPoint</th><th>Access</th></tr></thead>
<tbody>
<tr><td>Standard- und Klassenmodule</td><td class="yes">ja</td><td class="yes">ja</td><td class="yes">ja</td><td class="yes">ja</td></tr>
<tr><td>UserForms</td><td class="yes">ja</td><td class="yes">ja</td><td class="yes">ja</td><td class="no">in Access nicht vorhanden</td></tr>
<tr><td>Dokumentmodule</td><td class="yes">Arbeitsmappe, Tabellenblätter</td><td class="yes">ThisDocument</td><td class="yes">Folienmodule</td><td class="yes">Code von Formularen und Berichten</td></tr>
<tr><td>Verweise mit <code data-fixed="">references</code> verwalten</td><td class="yes">ja</td><td class="yes">ja</td><td class="yes">ja</td><td class="part">nach 0.6.0a4</td></tr>
<tr><td>Bidirektionale Bearbeitung von Dokumentmodulen</td><td class="yes">ja</td><td class="yes">ja</td><td class="no">nein</td><td class="no">nein</td></tr>
<tr><td>Dokument nach der Synchronisation gespeichert</td><td class="yes">ja</td><td class="yes">ja</td><td class="yes">ja</td><td class="part">Access speichert das Modul</td></tr>
<tr><td>Zusätzliche Option</td><td><code data-fixed="">--xlwings</code></td><td></td><td></td><td></td></tr>
</tbody>
</table></div>
~~~

(apps-excel)=
## Excel

~~~{raw} html
<p><code data-fixed="">ThisWorkbook</code> und jedes Tabellenblatt haben ein eigenes Modul. vba-edit exportiert jedes davon als <code data-fixed="">.cls</code>-Datei. Arbeitsmappen enthalten oft viele leere Blattmodule. Mit <code data-fixed="">--skip-empty</code> lässt du diese beim Export aus.</p>
~~~

~~~{raw} html
<p><strong>Bearbeitung mit xlwings.</strong> vba-edit ist aus der VBA-Bearbeitungsfunktion von <a href="https://www.xlwings.org/">xlwings</a> entstanden. Wenn du das Python-Paket und xlwings installiert hast, kannst du den Befehl mit <code data-fixed="">--xlwings</code> (kurz <code data-fixed="">-x</code>) über xlwings ausführen. vba-edit liest zuerst die Konfigurationsdatei und übergibt die Datei, den Arbeitsordner und <code data-fixed="">--verbose</code>. Header, Rubberduck-Ordner, Filter und Verweise setzen den nativen Modus voraus. Die eigenständigen Programme enthalten kein xlwings.</p>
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

(apps-access)=
## Access

~~~{raw} html
<ul>
<li><strong>Die Datenbank bleibt geöffnet.</strong> Auch nach einer Bearbeitungssitzung bleibt die Datenbank in Access geöffnet. Schliesse sie selbst, wenn du fertig bist.</li>
<li><strong>Code von Formularen und Berichten.</strong> Der Code eines Formulars oder Berichts steht in einem Modul namens <code data-fixed="">Form_&lt;name&gt;</code> oder <code data-fixed="">Report_&lt;name&gt;</code>. vba-edit exportiert es als <code data-fixed="">.cls</code>-Datei. Die Befehle <code data-fixed="">import</code> und <code data-fixed="">edit</code> aktualisieren das bestehende Modul direkt <span class="badge new">0.6</span>. Das Formular selbst mit seinen Steuerelementen und seinem Layout wird nicht exportiert.</li>
<li><strong>Ein Import kann solche Module nicht anlegen.</strong> Erstelle zuerst das Formular oder den Bericht in Access und aktiviere die Eigenschaft <em>Has Module</em>. Wähle für ein gewöhnliches Modul einen Namen, der weder mit <code data-fixed="">Form_</code> noch mit <code data-fixed="">Report_</code> beginnt.</li>
<li><strong>Speichern.</strong> Access speichert jedes Modul einzeln. vba-edit speichert ein erneut importiertes Modul gleich ab, damit Access später nicht nach einem Namen fragt.</li>
<li><strong>Vertrauen.</strong> In Access musst du der Datenbank vertrauen. Das Kontrollkästchen im Trust Center ist dafür nicht massgebend. Mehr dazu erfährst du unter <a href="trust.html">VBA-Zugriff erlauben</a>.</li>
<li><strong>Verweise.</strong> Die Befehle unter <a href="references.html"><code data-fixed="">references</code></a> funktionieren in Access mit Versionen <a href="versions.html#after-a4">nach 0.6.0a4</a>.</li>
</ul>
~~~
