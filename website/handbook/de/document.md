# Welches Dokument wird verwendet?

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

~~~{raw} html
<p>Bei jedem Befehl, der mit einem Dokument arbeitet, kannst du die Datei mit <code data-fixed="">--file</code> (kurz <code data-fixed="">-f</code>) angeben. Ohne diese Option verwendet vba-edit das gerade aktive Dokument der Anwendung. Gibst du eine Datei an, öffnet vba-edit sie, sofern sie noch nicht geöffnet ist.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export                          <span class="c"># die aktive <span data-app-noun="">Excel-Datei</span></span>
<span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm           <span class="c"># diese Datei</span></pre>
~~~

~~~{raw} html
<p>Wenn kein Dokument geöffnet ist und du keine Datei angibst, bricht der Befehl ab und fordert dich auf, <code data-fixed="">--file</code> anzugeben.</p>
~~~

## Dateiformate

~~~{raw} html
<p>Die gängigen Formate sind <code data-fixed="">.xlsm</code>, <code data-fixed="">.xlsb</code> und <code data-fixed="">.xls</code> für Excel, <code data-fixed="">.docm</code> für Word, <code data-fixed="">.pptm</code> für PowerPoint sowie <code data-fixed="">.accdb</code> und <code data-fixed="">.mdb</code> für Access. Auch Vorlagen und Add-Ins (<code data-fixed="">.xltm</code>, <code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.potm</code> usw.) ordnet vba-edit der jeweiligen Anwendung zu. Sie funktionieren voraussichtlich, wurden aber erst wenig getestet.</p>
~~~

~~~{raw} html
<p>Wenn du eine Datei dem falschen Werkzeug übergibst, etwa eine Arbeitsmappe an <code data-fixed="">word-vba</code>, nennt dir die Meldung <em>extension mismatch</em> das passende Werkzeug.</p>
~~~

## Was bleibt danach geöffnet?

| Befehl | Danach |
| --- | --- |
| `export` | Schliesst das Dokument ohne Speichern, auch wenn es bereits geöffnet war. Sind keine weiteren Dokumente geöffnet, wird auch die Anwendung geschlossen; Access wird immer geschlossen. Mit `--keep-open` bleibt beides offen. |
| `import` | Das Dokument wird gespeichert und bleibt offen. |
| `edit` | Das Dokument bleibt geöffnet und wird nach jeder synchronisierten Änderung gespeichert. |

~~~{raw} html
<div class="callout warn"><p class="callout-title">Vor dem Export speichern</p><p><code>export</code> schliesst das Dokument ohne Speichern, auch bei ungespeicherten Änderungen. Speichere es zuerst oder verwende <code data-fixed="">--keep-open</code>. Ausnahme: <code data-fixed="">powerpoint-vba export</code> schliesst die Präsentation nicht.</p></div>
~~~
