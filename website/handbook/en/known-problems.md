# Known problems in 0.5.1

These are defects of this version, described where they matter in this guide and corrected in the development version. They are collected here so that you can check your workflow against them.

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Problem</th><th>What to do in 0.5.1</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">export</code> closes a document you had open, without saving</td><td>Save first, or use <code data-fixed="">--keep-open</code>. <a href="document.html">More</a></td></tr>
<tr><td>A UserForm without a header in its file is replaced by an empty form on import</td><td>Export with <code data-fixed="">--in-file-headers</code>. <a href="import.html">More</a></td></tr>
<tr><td><code data-fixed="">.header</code> files are not read on import; classes lose their attributes</td><td>Export with <code data-fixed="">--in-file-headers</code>. <a href="headers.html">More</a></td></tr>
<tr><td>A failed import can leave a module empty or missing, or add a stray module</td><td>Keep a backup; import again after correcting the cause. <a href="import.html">More</a></td></tr>
<tr><td><code data-fixed="">export</code> and <code data-fixed="">import</code> end with exit code 0 although modules failed</td><td>Read the output. <a href="export.html#export-result">More</a></td></tr>
<tr><td><code data-fixed="">check</code> overwrites or deletes <code data-fixed="">test.xlsm</code> (<code data-fixed="">.docm</code>, <code data-fixed="">.pptm</code>, <code data-fixed="">.accdb</code>) in the current directory and closes the application</td><td>Run it from an empty folder, application closed. <a href="check.html">More</a></td></tr>
<tr><td>A <code data-fixed="">references</code> command with <code data-fixed="">-f</code> closes an open document without saving</td><td>Save or close the document first. <a href="references.html">More</a></td></tr>
<tr><td><code data-fixed="">--with-references</code> does nothing on <code data-fixed="">export</code> and <code data-fixed="">import</code></td><td>Use the <code data-fixed="">references</code> commands. <a href="references.html#with-references">More</a></td></tr>
<tr><td><code data-fixed="">--encoding</code> does not convert, <code data-fixed="">--detect-encoding</code> does not detect</td><td>Stay with the default code page. <a href="encoding.html">More</a></td></tr>
<tr><td>A config file that cannot be read does not stop the command</td><td>Test a new config file with <code data-fixed="">references list</code>. <a href="config.html">More</a></td></tr>
<tr><td><code data-fixed="">--rubberduck-folders</code>: UserForms in folders import unreliably; <code data-fixed="">edit</code> re-exports modules in subfolders at start</td><td>No folder annotation on forms; <code data-fixed="">import</code> before <code data-fixed="">edit</code>. <a href="folders.html">More</a></td></tr>
<tr><td>Access: form and report code cannot be imported; <code data-fixed="">references</code> do not work</td><td>Export only; change that code in Access. <a href="apps.html#apps-access">More</a></td></tr>
<tr><td><code data-fixed="">powerpoint-vba export</code> leaves the presentation open</td><td>Close it yourself. <a href="apps.html#apps-powerpoint">More</a></td></tr>
</tbody>
</table></div>
~~~
