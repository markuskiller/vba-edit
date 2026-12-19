# edit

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

The command you will use most. It exports the code, then keeps running and copies each saved file into the document.

~~~{raw} html
<div class="synopsis"><b>excel-vba edit</b> [-f FILE] [--vba-directory DIR]
    [--save-headers | --in-file-headers] [--save-metadata]
    [--rubberduck-folders] [--encoding ENC | --detect-encoding]
    [--with-references] [--open-folder] [--force-overwrite] [--conf FILE]
    [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

## What happens, step by step

~~~{raw} html
<ol>
<li><strong>Start.</strong> Modules that have no file yet are exported. Files that already exist are left as they are, and they are not pushed into Office at this point either. If your files are newer than the document, run <code data-fixed="">import</code> once before you start. One exception: with <a href="folders.html"><code data-fixed="">--rubberduck-folders</code></a>, modules that live in a subfolder are exported again at every start, which overwrites their files.</li>
<li><strong>Watch.</strong> The folder is watched for <code data-fixed="">.bas</code>, <code data-fixed="">.cls</code> and <code data-fixed="">.frm</code> files (including subfolders with <a href="folders.html"><code data-fixed="">--rubberduck-folders</code></a>).</li>
<li><strong>Save.</strong> When you save a file, its module is updated in the document and the document is saved. A new file becomes a new module.</li>
<li><strong>Stop.</strong> <kbd>Ctrl</kbd>+<kbd>C</kbd> ends the session. The document stays open.</li>
</ol>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Three things to know</p>
<ul>
<li><strong>Deleting a file deletes the module</strong> in the VBA project. Document modules such as <code data-fixed="">ThisWorkbook</code> cannot be deleted and stay.</li>
<li><strong>Changes typed into the VBA editor are not copied back</strong> to your files. Run <code data-fixed="">export</code> to fetch them.</li>
<li><strong>Closing the document ends the session.</strong> Edits you save afterwards are not lost, because they are in your files, but nothing applies them by itself: a new edit session leaves existing files alone (step 1). Run <code data-fixed="">import</code> once, then start <code data-fixed="">edit</code> again.</li>
</ul>
</div>
~~~

~~~{raw} html
<p>What a save does to a class module or UserForm depends on where its header is; read <a href="import.html">what import does to each kind of module</a> before you edit those in a session. <code data-fixed="">.header</code> files are not watched and not read.</p>
~~~

~~~{raw} html
<p>Two options exist only on other commands: <code data-fixed="">--skip-empty</code> (export and import) and <code data-fixed="">--keep-open</code> (export).</p>
~~~
