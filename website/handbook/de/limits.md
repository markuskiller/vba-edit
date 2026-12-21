# Bekannte Einschränkungen

~~~{raw} html
<ul>
<li><strong>Du brauchst Windows und die Desktopversion von Office.</strong> vba-edit steuert Office über die Automatisierungsschnittstelle von Windows. Office für Mac und Office im Web werden nicht unterstützt.</li>
<li><strong>OneDrive und SharePoint.</strong> Verwende den lokalen Pfad. Nach dem Ende einer Sitzung prüft der nächste Befehl die Webadresse anhand der in Windows registrierten OneDrive-Ordner. Fehlt die Zuordnung oder ist sie mehrdeutig, speichere und schliesse das Dokument. Gib den lokalen Pfad mit <code data-fixed="">--file</code> an. Wähle für synchronisierte VBA-Ordner im Explorer <strong>Immer auf diesem Gerät behalten</strong> und warte, bis alle Dateien heruntergeladen sind.</li>
<li><strong>Das Layout von Formularen gestaltest du in Office.</strong> vba-edit überträgt die <code data-fixed="">.frx</code>-Datei einer UserForm mit. Du kannst sie aber nicht als Text bearbeiten. Bei Access-Formularen und -Berichten exportiert vba-edit nur den Code.</li>
<li><strong>Bei Synchronisation in eine Richtung erkennt <code data-fixed="">edit</code> keine Änderungen im VBA-Editor.</strong> Verwende <code data-fixed="">export</code> oder den experimentellen <a href="bidirectional.html">bidirektionalen Modus</a>.</li>
<li><strong>Die bidirektionale Bearbeitung unterstützt nur Standard- und Dokumentmodule.</strong> Sie ist noch experimentell.</li>
<li><strong>Eine Änderung an der <code data-fixed="">.header</code>-Datei allein löst keine Synchronisierung aus.</strong> Speichere auch die zugehörige Codedatei.</li>
<li><strong>Vorlagen und Add-Ins</strong> (<code data-fixed="">.xltm</code>, <code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.potm</code>) funktionieren wahrscheinlich, sind aber bisher kaum getestet.</li>
<li><strong>Passwortgeschützte VBA-Projekte</strong> musst du zuerst im VBA-Editor entsperren, damit Office den Zugriff auf den Code erlaubt.</li>
</ul>
~~~
