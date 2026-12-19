# export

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

Writes every module to a file, once. Use it for a first snapshot, before a commit, or to fetch changes that were made in the VBA editor.

~~~{raw} html
<div class="synopsis"><b>excel-vba export</b> [-f FILE] [--vba-directory DIR]
    [--save-headers | --in-file-headers] [--save-metadata]
    [--rubberduck-folders] [--encoding ENC | --detect-encoding]
    [--with-references] [--skip-empty] [--keep-open] [--open-folder]
    [--force-overwrite] [--conf FILE] [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<dl class="opts">
<div><dt>--skip-empty</dt><dd>Leaves out modules without code. Handy for workbooks with dozens of empty sheet modules.</dd></div>
<div><dt>--keep-open</dt><dd>Keeps the document open after the export. Without it the document is closed without saving, also one that you had open (see <a href="document.html">what stays open</a>).</dd></div>
<div><dt>--open-folder</dt><dd>Opens the export folder in File Explorer when done.</dd></div>
<div><dt>--force-overwrite</dt><dd>Skips the <a href="safety.html">confirmation prompts</a>. Meant for scripts.</dd></div>
<div><dt>--save-metadata <small>-m</small></dt><dd>Writes <code data-fixed="">vba_metadata.json</code> beside the code (see <a href="files.html">what ends up on disk</a>).</dd></div>
</dl>
~~~

~~~{raw} html
<p>If the folder already contains VBA files, <code data-fixed="">export</code> asks before it replaces them. See <a href="safety.html">safety prompts</a> for what that looks like.</p>
~~~

(export-result)=
## Result and exit code

~~~{raw} html
<p>If a module cannot be exported, the error is logged as <code data-fixed="">Failed to export component …</code> and the other modules are still written. The command ends with exit code 0 all the same, even if no module could be exported. Read the output before you rely on the files.</p>
~~~
