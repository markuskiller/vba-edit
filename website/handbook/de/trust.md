# Zugriff auf VBA erlauben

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

Damit andere Programme auf den VBA-Code zugreifen können, musst du den Zugriff in Excel, Word und PowerPoint einmal pro Anwendung erlauben. Aktiviere dazu das folgende Kontrollkästchen.

~~~{raw} html
<p aria-label="Menüpfad in Office" class="crumbs"><span>Datei</span><i>›</i><span>Optionen</span><i>›</i><span>Trust Center</span><i>›</i><span>Einstellungen für das Trust Center…</span><i>›</i><span>Makroeinstellungen</span><i>›</i><span>☑ Zugriff auf das VBA-Projektobjektmodell vertrauen</span></p>
~~~

In Access gibt es dieses Kontrollkästchen nicht. Hier muss Access der Datenbank vertrauen. Lege sie an einem vertrauenswürdigen Speicherort ab oder aktiviere den Inhalt, wenn Access dich dazu auffordert.

~~~{raw} html
<p>Ohne diese Freigabe bricht vba-edit mit der Meldung <em>Cannot access VBA project</em> ab und verweist dich auf das Trust Center. Mit dem Befehl <a href="check.html"><code data-fixed="">check</code></a> prüfst du die Einstellung.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check</pre>
~~~
