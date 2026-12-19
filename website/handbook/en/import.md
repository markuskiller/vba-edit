# import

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
<p>Reads the files in the folder and updates the document, once. It is the counterpart to <code data-fixed="">export</code> and what you run after editing without a live session.</p>
~~~

~~~{raw} html
<div class="synopsis"><b>excel-vba import</b> [-f FILE] [--vba-directory DIR]
    [--rubberduck-folders] [--encoding ENC | --detect-encoding]
    [--with-references] [--skip-empty]
    [--conf FILE] [--verbose] [--logfile [FILE]] [--no-color]</div>
~~~

~~~{raw} html
<p>There are no header options here. <code data-fixed="">import</code> looks for a header at the top of each file. Separate <code data-fixed="">.header</code> files are not read in this version, so a file without a header of its own is imported as code only.</p>
~~~

## What import does to each kind of module

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Module</th><th>Header in the file (<code data-fixed="">--in-file-headers</code>)</th><th>No header in the file</th></tr></thead>
<tbody>
<tr><td>Standard module</td><td colspan="2">Its code is replaced in place; a new file creates a new module.</td></tr>
<tr><td>Class module</td><td>Removed and imported afresh, with all its attributes.</td><td>Removed and created again with default attributes. Settings such as <code data-fixed="">VB_PredeclaredId</code> are lost.</td></tr>
<tr><td>UserForm</td><td>Removed and imported afresh, with its <code data-fixed="">.frx</code>.</td><td class="no">Replaced by an empty form. The layout is lost.</td></tr>
<tr><td>Document module</td><td colspan="2">Code is replaced in place. These modules belong to the document and cannot be created by an import.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<div class="callout danger">
<p class="callout-title">Import UserForms only with the header in the file</p>
<p>A <code data-fixed="">.frm</code> that was exported with <code data-fixed="">--save-headers</code> has no header of its own. Importing it, or saving it during an <code data-fixed="">edit</code> session, removes the form from the document and puts an empty one in its place, and the command reports success. Export projects that contain UserForms with <a href="headers.html"><code data-fixed="">--in-file-headers</code></a>. The same goes for class modules whose attributes matter.</p>
</div>
~~~

~~~{raw} html
<p>Modules that exist in the document but have no file are left alone: <code data-fixed="">import</code> never deletes anything. The same rules apply to every file you save during an <code data-fixed="">edit</code> session.</p>
~~~

~~~{raw} html
<p><strong>A failed update is not undone.</strong> If replacing a module's code fails half-way, the module can be left empty. A class module or UserForm whose re-import fails is missing from the document afterwards, and a stray <code data-fixed="">Class1</code>, <code data-fixed="">Module1</code> or <code data-fixed="">UserForm1</code> can appear in its place. Your files still hold the code: correct the cause, remove the stray module in the VBA editor, and import again. Keep a backup of the document.</p>
~~~

~~~{raw} html
<p>In Access, the code behind forms and reports <a href="apps.html#apps-access">cannot be imported</a> in this version.</p>
~~~

## Result and exit code

~~~{raw} html
<p>The command lists the files it found and reports each one as it goes. A file that cannot be imported is logged as <code data-fixed="">Failed to import …</code> and the run continues. The exit code is 0 either way, so read the output; there is no summary at the end. The document is saved and left open.</p>
~~~
