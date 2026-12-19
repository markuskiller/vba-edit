# Welches Dokument wird verwendet?

<!-- setup -->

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

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Befehl</th><th>Dokument von vba-edit geöffnet</th><th>Dokument bereits geöffnet</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">export</code></td><td>vba-edit schliesst das Dokument, ohne zu speichern. Hat vba-edit die Anwendung gestartet, schliesst es auch diese. Mit <code data-fixed="">--keep-open</code> bleibt beides geöffnet.</td><td>Bleibt unverändert geöffnet <span class="badge new">0.6</span></td></tr>
<tr><td><code data-fixed="">import</code></td><td>Wird gespeichert und bleibt geöffnet.</td><td>Wird gespeichert und bleibt geöffnet.</td></tr>
<tr><td><code data-fixed="">edit</code></td><td>Bleibt geöffnet. Jede synchronisierte Änderung wird gespeichert.</td><td>Bleibt geöffnet. Jede synchronisierte Änderung wird gespeichert.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p class="muted">In Version 0.5.1 schliesst <code data-fixed="">export</code> auch ein bereits geöffnetes Dokument, ohne zu speichern. Wenn du diese stabile Version verwendest, speichere das Dokument vor dem Export.</p>
~~~
