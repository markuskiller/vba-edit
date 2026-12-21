# import

<!-- setup -->

~~~{raw} html
<p>Reads the files in the folder and updates the document, once. It is the counterpart to <code data-fixed="">export</code> and what you run after editing without a live session.</p>
~~~

~~~{raw} html
<div class="synopsis"><b>excel-vba import</b> [-f FILE] [--vba-directory DIR]
    [--rubberduck-folders] [--include PATTERN …] [--exclude PATTERN …]
    [--encoding ENC | --detect-encoding] [--with-references] [--skip-empty]
    [--conf FILE] [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<p><code data-fixed="">import</code> looks for a header inside the file first, then in a separate <code data-fixed="">.header</code> file. A UserForm must have one. Before importing older files, check the <a href="versions.html#upgrade-files">changes to headers and folders</a>.</p>
~~~

## What import does to each kind of module

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Module</th><th>How it is updated</th></tr></thead>
<tbody>
<tr><td>Standard module</td><td>Its code is replaced in place; a new file creates a new module.</td></tr>
<tr><td>Class module</td><td>Code is replaced in place when the header is unchanged. Only a changed header, or member attributes such as <code data-fixed="">VB_UserMemId</code>, cause the module to be removed and imported afresh. <span class="badge new">0.6</span> A class that is new to the document is imported together with its header, whether that is in the file or in a <code data-fixed="">.header</code> file.</td></tr>
<tr><td>UserForm</td><td>Imported as a whole, with its <code data-fixed="">.frx</code>. A <code data-fixed="">.frm</code> without any header is refused, and the form in the document is left as it was. <span class="badge new">0.6</span></td></tr>
<tr><td>Document module</td><td>Code is replaced in place. These modules belong to the document and cannot be created by an import.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Modules that exist in the document but have no file are left alone: <code data-fixed="">import</code> never deletes anything.</p>
~~~

~~~{raw} html
<p><strong>If an update fails, the module is put back as it was.</strong> After a failed code replacement that is the previous code. A class module or UserForm that has to be replaced as a whole is copied first, a form together with its layout, and the copy is imported again when the new version cannot be. The file is then reported as failed, and the document still holds the original.</p>
~~~

## Result and exit code

~~~{raw} html
<div class="vba-marks"><span class="badge new">0.6</span></div>
~~~

~~~{raw} html
<p>The run ends with a summary such as <code data-fixed="">Imported 4 of 5 VBA files; 1 failed: Broken.bas</code>. If any file fails, the command returns a non-zero exit code. It still saves the successful updates and leaves the document open.</p>
~~~

~~~{raw} html
<p>To import only some files, add a <a href="filter.html">module filter</a>:</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import -f Budget.xlsm --vba-directory src --include "Rep*" Helpers.bas</pre>
~~~
