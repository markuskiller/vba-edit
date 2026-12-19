# Zugriff auf VBA erlauben

Damit andere Programme auf den VBA-Code zugreifen können, musst du den Zugriff in Excel, Word und PowerPoint einmal pro Anwendung erlauben. Aktiviere dazu das folgende Kontrollkästchen.

~~~{raw} html
<p aria-label="Menüpfad in Office" class="crumbs"><span>Datei</span><i>›</i><span>Optionen</span><i>›</i><span>Trust Center</span><i>›</i><span>Einstellungen für das Trust Center…</span><i>›</i><span>Makroeinstellungen</span><i>›</i><span>☑ Zugriff auf das VBA-Projektobjektmodell vertrauen</span></p>
~~~

In Access gibt es dieses Kontrollkästchen nicht. Hier muss Access der Datenbank vertrauen. Lege sie an einem vertrauenswürdigen Speicherort ab oder aktiviere den Inhalt, wenn Access dich dazu auffordert.

~~~{raw} html
<p>Ohne diese Freigabe bricht vba-edit mit der Meldung <em>Cannot access VBA project</em> ab und verweist dich auf das Trust Center. Mit dem Befehl <a href="check.html"><code data-fixed="">check</code></a> prüfst du die Einstellung.</p>
~~~

~~~{raw} html
<div class="term" data-cast="check">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">check</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba check</pre>
</div>
~~~
