# Excel, Word, PowerPoint, Access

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

The four tools behave alike. These are the differences.

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th></th><th>Excel</th><th>Word</th><th>PowerPoint</th><th>Access</th></tr></thead>
<tbody>
<tr><td>Standard and class modules</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td></tr>
<tr><td>UserForms</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td><td class="no">none in Access</td></tr>
<tr><td>Document modules</td><td class="yes">workbook, sheets</td><td class="yes">ThisDocument</td><td class="yes">slide modules</td><td class="part">form and report code: export only</td></tr>
<tr><td><code data-fixed="">references</code> commands</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td><td class="no">no</td></tr>
<tr><td>Document saved after a sync</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td><td class="part">Access saves modules itself</td></tr>
<tr><td>Extra option</td><td><code data-fixed="">--xlwings</code></td><td></td><td></td><td></td></tr>
</tbody>
</table></div>
~~~

(apps-excel)=
## Excel

~~~{raw} html
<p><code data-fixed="">ThisWorkbook</code> and every sheet have their own module, which exports as a <code data-fixed="">.cls</code> file. Workbooks often carry many empty sheet modules; <code data-fixed="">--skip-empty</code> keeps them out of your folder.</p>
~~~

~~~{raw} html
<p>Excel cannot open two workbooks with the same file name. If another workbook of that name is open, commands fail with <em>'NoneType' object has no attribute 'VBProject'</em>; close the other one.</p>
~~~

~~~{raw} html
<p><strong>The xlwings wrapper.</strong> vba-edit grew out of the VBA editing feature of <a href="https://www.xlwings.org/">xlwings</a>. <code data-fixed="">--xlwings</code> (short <code data-fixed="">-x</code>) hands the command to xlwings instead, for comparison or as a fallback. xlwings must be installed. In this mode only the file, the folder and <code data-fixed="">--verbose</code> are passed on: headers, folders, references and config files are features of the native mode and do not apply.</p>
~~~

~~~{raw} html
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --xlwings</pre>
~~~

(apps-word)=
## Word

~~~{raw} html
<p><code data-fixed="">ThisDocument</code> exports as a <code data-fixed="">.cls</code> file. Word projects often reference templates such as <code data-fixed="">Normal</code> or your own <code data-fixed="">.dotm</code> files; those appear as <a href="references.html">references</a>, and a reference to your own template is the classic case for a shared references file.</p>
~~~

(apps-powerpoint)=
## PowerPoint

~~~{raw} html
<p>Without <code data-fixed="">--file</code>, the tool uses the presentation in the active window, so a presentation must be open in a window. If a slide show is running, the tool uses that presentation.</p>
~~~

~~~{raw} html
<p><code data-fixed="">powerpoint-vba export</code> does not close the presentation afterwards in this version: closing fails, and the presentation, and a PowerPoint that vba-edit started, stay open. Close them yourself.</p>
~~~

(apps-access)=
## Access

~~~{raw} html
<ul>
<li><strong>The database stays open.</strong> An edit session leaves the database open in Access; close it yourself when you are done.</li>
<li><strong>Form and report code is export-only.</strong> The code behind a form or report is a module named <code data-fixed="">Form_&lt;name&gt;</code> or <code data-fixed="">Report_&lt;name&gt;</code>, and it exports as a <code data-fixed="">.cls</code> file. It cannot be brought back in this version: <code data-fixed="">import</code> and <code data-fixed="">edit</code> take such a file for a class module, leave the form's code as it was, add a stray class module such as <code data-fixed="">Class1</code> to the database, and report success. Change form and report code in Access, and run <code data-fixed="">export</code> to bring your files up to date. The form itself, with its controls and layout, is not exported.</li>
<li><strong>Saving.</strong> Access saves modules individually rather than as part of one document. After a class module was imported, Access may ask for a module name when you next save.</li>
<li><strong>Trust.</strong> Access needs a trusted database rather than the Trust Center checkbox; see <a href="trust.html">allow VBA access</a>.</li>
<li><strong>References.</strong> The <a href="references.html"><code data-fixed="">references</code></a> commands and <code data-fixed="">--with-references</code> do not work with Access in this version.</li>
</ul>
~~~
