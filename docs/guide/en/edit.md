# edit

<!-- setup -->

The command you will use most. It exports the code, then keeps running and copies each saved file into the document.

~~~{raw} html
<div class="synopsis"><b>excel-vba edit</b> [-f FILE] [--vba-directory DIR]
    [--save-headers | --in-file-headers] [--save-metadata]
    [--rubberduck-folders] [--include PATTERN …] [--exclude PATTERN …]
    [--encoding ENC | --detect-encoding] [--with-references]
    [--bidirectional [--sync-resolve {office,files} --sync-component NAME]]
    [--open-folder] [--force-overwrite] [--conf FILE]
    [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<div class="term" data-cast="edit">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">a complete edit session</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src</pre>
</div>
~~~

## What happens, step by step

~~~{raw} html
<ol>
<li><strong>Start.</strong> With the same header settings, vba-edit exports missing files and leaves existing files alone. Confirming a <a href="safety.html">header mode change</a> can replace existing files. If your files are newer than the document, run <a href="import.html"><code data-fixed="">import</code></a> once before you start.</li>
<li><strong>Watch.</strong> The folder is watched for <code data-fixed="">.bas</code>, <code data-fixed="">.cls</code> and <code data-fixed="">.frm</code> files (including subfolders with <a href="folders.html"><code data-fixed="">--rubberduck-folders</code></a>).</li>
<li><strong>Save.</strong> Saving a file updates its module. A new file becomes a new module. Excel, Word and PowerPoint save the whole document, including other pending changes. Access saves individual modules.</li>
<li><strong>Stop.</strong> <kbd>Ctrl</kbd>+<kbd>C</kbd> ends the session. The document stays open.</li>
</ol>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Three things to know</p>
<ul>
<li><strong>Deleting a file deletes the module</strong> in the VBA project. Document modules such as <code data-fixed="">ThisWorkbook</code> cannot be deleted and stay. Stop the session before switching Git branches.</li>
<li><strong>Changes typed into the VBA editor are not copied back</strong> to your files. Run <code data-fixed="">export</code> to fetch them, or use <a href="bidirectional.html"><code data-fixed="">--bidirectional</code></a>.</li>
<li><strong>Closing the document ends the session.</strong> Edits you save afterwards are not lost, because they are in your files, but nothing applies them by itself: a new edit session leaves existing files alone (step 1). Run <code data-fixed="">import</code> once, then start <code data-fixed="">edit</code> again.</li>
</ul>
</div>
~~~

~~~{raw} html
<p>Editing a <code data-fixed="">.header</code> file on its own does not trigger a sync. Save the matching code file as well and the whole module is brought across.</p>
~~~

~~~{raw} html
<p>Two options exist only on other commands: <code data-fixed="">--skip-empty</code> (export and import) and <code data-fixed="">--keep-open</code> (export).</p>
~~~
