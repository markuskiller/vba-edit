# Which document is used

<!-- setup -->

~~~{raw} html
<p>Every command that works on a document accepts <code data-fixed="">--file</code> (short <code data-fixed="">-f</code>). Without it, the tool uses the document that is currently active in the application. With it, the tool opens the file if it is not open yet.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export                          <span class="c"># the active <span data-app-noun="">workbook</span></span>
<span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm           <span class="c"># this file</span></pre>
~~~

~~~{raw} html
<p>If nothing is open and no file is given, the command stops and asks for <code data-fixed="">--file</code>.</p>
~~~

## File types

~~~{raw} html
<p>The everyday formats are <code data-fixed="">.xlsm</code>, <code data-fixed="">.xlsb</code>, <code data-fixed="">.xls</code> for Excel, <code data-fixed="">.docm</code> for Word, <code data-fixed="">.pptm</code> for PowerPoint, and <code data-fixed="">.accdb</code>, <code data-fixed="">.mdb</code> for Access. Templates and add-ins (<code data-fixed="">.xltm</code>, <code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.potm</code> and so on) are recognised as belonging to their application and are likely to work, but have seen little testing.</p>
~~~

~~~{raw} html
<p>Hand a file to the wrong tool, say a workbook to <code data-fixed="">word-vba</code>, and you get an <em>extension mismatch</em> message naming the tool to use instead.</p>
~~~

## What stays open afterwards

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Command</th><th>Document it opened itself</th><th>Document that was already open</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">export</code></td><td>Closed again without saving; the application is closed too if vba-edit started it. <code data-fixed="">--keep-open</code> leaves both open.</td><td>Left open, untouched <span class="badge new">0.6</span></td></tr>
<tr><td><code data-fixed="">import</code></td><td>Saved and left open.</td><td>Saved and left open.</td></tr>
<tr><td><code data-fixed="">edit</code></td><td>Left open; saved after each synced change.</td><td>Left open; saved after each synced change.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p class="muted">Switching versions? Check <a href="versions.html#upgrade-documents">which documents stay open</a>.</p>
~~~
