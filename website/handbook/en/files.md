# What ends up on disk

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

Each component of the VBA project becomes one file, named after the component:

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>In the VBA project</th><th>File</th><th>Notes</th></tr></thead>
<tbody>
<tr><td>Standard module</td><td><code data-fixed="">Name.bas</code></td><td></td></tr>
<tr><td>Class module</td><td><code data-fixed="">Name.cls</code></td><td></td></tr>
<tr><td>UserForm</td><td><code data-fixed="">Name.frm</code> + <code data-fixed="">Name.frx</code></td><td>The <code data-fixed="">.frx</code> holds the binary layout. Needs a <a href="headers.html">header option</a>.</td></tr>
<tr><td>Document module</td><td><code data-fixed="">Name.cls</code></td><td><code data-fixed="">ThisWorkbook</code>, sheet modules, <code data-fixed="">ThisDocument</code>, slide modules, and Access <code data-fixed="">Form_…</code> / <code data-fixed="">Report_…</code> code.</td></tr>
</tbody>
</table></div>
~~~

The sample workbook used throughout these docs exports like this:

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src</pre>
~~~

~~~{raw} html
<div class="tree"><span class="d">src\</span>
├── Helpers.bas
├── Invoice.cls
├── Reporting.bas
├── Sheet1.cls
└── ThisWorkbook.cls</div>
~~~

Depending on the options you use, a few more files can appear in the same folder:

~~~{raw} html
<dl class="opts">
<div><dt>Name.header</dt><dd>The module's header (version line, attributes), written by <a href="headers.html"><code data-fixed="">--save-headers</code></a>. Not read back by <code data-fixed="">import</code> in this version.</dd></div>
<div><dt>vba_metadata.json</dt><dd>Written by <code data-fixed="">--save-metadata</code>, and automatically whenever UserForms are exported. It records the source document, the export date, the header mode and the encoding and type of each module. vba-edit uses it to notice when you switch header mode.</dd></div>
<div><dt>&lt;document&gt;_refs.toml</dt><dd>The project's library references, written by <a href="references.html#with-references"><code data-fixed="">--with-references</code></a>.</dd></div>
</dl>
~~~

~~~{raw} html
<p><strong>Where the folder is.</strong> By default the files are written next to the document. <code data-fixed="">--vba-directory DIR</code> chooses another folder and creates it if needed; a relative path is taken from the directory you run the command in. The value may contain <a href="config.html#placeholders">placeholders</a> such as <code data-fixed="">{file.name}</code>.</p>
~~~

~~~{raw} html
<p><strong>Document modules in other languages.</strong> Office names these modules in its interface language: <code data-fixed="">ThisWorkbook</code> is <code data-fixed="">DieseArbeitsmappe</code> in German and <code data-fixed="">CeClasseur</code> in French, sheets are <code data-fixed="">Tabelle1</code> or <code data-fixed="">Feuil1</code>. vba-edit recognises the common localized names, and otherwise goes by the module's header, which is one more reason to export with <a href="headers.html"><code data-fixed="">--in-file-headers</code></a>.</p>
~~~
