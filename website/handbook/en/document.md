# Which document is used

~~~{raw} html
<div aria-label="Your setup" class="setup" role="group">
<span class="setup-label">Your setup</span>
<span aria-label="Office application" class="seg" role="group">
<button data-tool="excel" type="button"><i class="dot"></i>Excel</button>
<button data-tool="word" type="button"><i class="dot"></i>Word</button>
<button data-tool="powerpoint" type="button"><i class="dot"></i>PowerPoint</button>
<button data-tool="access" type="button"><i class="dot"></i>Access</button>
</span>
<span aria-label="How you run the tool" class="seg" role="group">
<button data-run="uvx" type="button">uvx</button><button data-run="installed" type="button">installed</button>

<button data-run="exe" type="button">.exe</button>
</span>
<span class="setup-hint">Commands follow your choice. Terminal samples show Excel.</span>
</div>
~~~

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
<thead><tr><th>Command</th><th>Afterwards</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">export</code></td><td>The document is closed without saving, whether vba-edit opened it or you had it open. The application is closed too when no other document is open in it; Access is always closed. <code data-fixed="">--keep-open</code> leaves both open.</td></tr>
<tr><td><code data-fixed="">import</code></td><td>Saved and left open.</td></tr>
<tr><td><code data-fixed="">edit</code></td><td>Left open; saved after each synced change.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Save before you export</p>
<p><code data-fixed="">export</code> closes the document without saving, even if you had it open with unsaved changes. Save it first, or add <code data-fixed="">--keep-open</code>. (<code data-fixed="">powerpoint-vba export</code> is the exception: it fails to close the presentation and leaves it open.)</p>
</div>
~~~
