# export

<!-- setup -->

Writes every module to a file, once. Use it for a first snapshot, before a commit, or to fetch changes that were made in the VBA editor.

~~~{raw} html
<div class="synopsis"><b>excel-vba export</b> [-f FILE] [--vba-directory DIR]
    [--save-headers | --in-file-headers] [--save-metadata]
    [--rubberduck-folders] [--include PATTERN …] [--exclude PATTERN …]
    [--encoding ENC | --detect-encoding] [--with-references]
    [--skip-empty] [--keep-open] [--open-folder] [--force-overwrite]
    [--conf FILE] [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<dl class="opts">
<div><dt>--skip-empty</dt><dd>Leaves out modules without code. Handy for workbooks with dozens of empty sheet modules.</dd></div>
<div><dt>--keep-open</dt><dd>Keeps the document open after the export, for a look at the result. Without it, a document that vba-edit opened is closed again.</dd></div>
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
<p>If a module cannot be exported, the others are still written. The run then ends with a message such as <code data-fixed="">1 of 5 VBA components could not be exported: Broken</code> and a non-zero exit code, and an <code data-fixed="">edit</code> session does not start. Fix the cause, or leave the module out with <a href="filter.html"><code data-fixed="">--exclude</code></a>.</p>
~~~
