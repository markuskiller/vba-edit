# Excel, Word, PowerPoint, Access

<!-- setup -->

The four tools behave alike. These are the differences.

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th></th><th>Excel</th><th>Word</th><th>PowerPoint</th><th>Access</th></tr></thead>
<tbody>
<tr><td>Standard and class modules</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td></tr>
<tr><td>UserForms</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td><td class="no">none in Access</td></tr>
<tr><td>Document modules</td><td class="yes">workbook, sheets</td><td class="yes">ThisDocument</td><td class="yes">slide modules</td><td class="yes">form and report code</td></tr>
<tr><td><code data-fixed="">references</code> commands</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td></tr>
<tr><td>Bidirectional: document modules</td><td class="yes">yes</td><td class="yes">yes</td><td class="no">no</td><td class="no">no</td></tr>
<tr><td>Document saved after a sync</td><td class="yes">yes</td><td class="yes">yes</td><td class="yes">yes</td><td class="part">Access saves the module</td></tr>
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
<p><strong>The xlwings wrapper.</strong> vba-edit grew out of the VBA editing feature of <a href="https://www.xlwings.org/">xlwings</a>. With the Python package and xlwings installed, <code data-fixed="">--xlwings</code> (short <code data-fixed="">-x</code>) runs the command through xlwings. vba-edit reads the config first and passes on the file, working folder and <code data-fixed="">--verbose</code>. Headers, Rubberduck folders, filters and references require native mode. Standalone executables omit xlwings.</p>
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

(apps-access)=
## Access

~~~{raw} html
<ul>
<li><strong>The database stays open.</strong> An edit session leaves the database open in Access; close it yourself when you are done.</li>
<li><strong>Form and report code.</strong> The code behind a form or report is a module named <code data-fixed="">Form_&lt;name&gt;</code> or <code data-fixed="">Report_&lt;name&gt;</code>. It exports as a <code data-fixed="">.cls</code> file, and <code data-fixed="">import</code> and <code data-fixed="">edit</code> update it in place <span class="badge new">0.6</span>. The form itself, with its controls and layout, is not exported.</li>
<li><strong>Such modules cannot be created by an import.</strong> Create the form or report in Access and set its <em>Has Module</em> property first. For an ordinary module, pick a name that does not start with <code data-fixed="">Form_</code> or <code data-fixed="">Report_</code>.</li>
<li><strong>Saving.</strong> Access saves modules individually rather than as part of one document; vba-edit saves a module it has re-imported so that Access does not ask for a name later.</li>
<li><strong>Trust.</strong> Access needs a trusted database rather than the Trust Center checkbox; see <a href="trust.html">allow VBA access</a>.</li>
<li><strong>References.</strong> Review <a href="references.html">the database engine library (DAO)</a> before syncing.</li>
</ul>
~~~
