# Headers and UserForms

~~~{raw} html
<p>Every VBA module carries a header that the VBA editor hides from you: a version line, sometimes a <code data-fixed="">BEGIN … END</code> block, and <code data-fixed="">Attribute VB_…</code> lines. For a standard module the header says little. For a class it holds settings such as <code data-fixed="">VB_PredeclaredId</code>, and for a UserForm it holds the whole link to its layout. You choose where that header goes on export:</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Option</th><th>Code file contains</th><th>Header goes to</th><th>Good for</th></tr></thead>
<tbody>
<tr><td><em>none</em> (default)</td><td>code only</td><td>nowhere</td><td>Projects with only standard modules and simple classes.</td></tr>
<tr><td><code data-fixed="">--in-file-headers</code></td><td>header + code</td><td>the same file</td><td>Everything you want to import again: complete, self-contained modules. The choice for Git, for classes with attributes and for UserForms.</td></tr>
<tr><td><code data-fixed="">--save-headers</code></td><td>code only</td><td><code data-fixed="">Name.header</code></td><td>Snapshots for reading and comparing. <code data-fixed="">import</code> and <code data-fixed="">edit</code> do not read <code data-fixed="">.header</code> files in this version.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>The two options exclude each other. With <code data-fixed="">--in-file-headers</code>, a class module file looks like this:</p>
~~~

~~~{raw} html
<div class="codebox" data-label="src\Invoice.cls">
<pre data-fixed="">VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Invoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
<span class="k">Option Explicit</span></pre>
</div>
~~~

## UserForms: use --in-file-headers

~~~{raw} html
<p>A form without its header cannot be rebuilt. If a project contains UserForms and you give no header option, <code data-fixed="">export</code> and <code data-fixed="">edit</code> stop with an error that asks you to add <code data-fixed="">--in-file-headers</code> or <code data-fixed="">--save-headers</code>.</p>
~~~

~~~{raw} html
<div class="callout danger">
<p class="callout-title">--save-headers is export-only for forms</p>
<p>Both options let the export run, but only <code data-fixed="">--in-file-headers</code> produces a <code data-fixed="">.frm</code> that can be imported again. A form exported with <code data-fixed="">--save-headers</code> is <a href="import.html">replaced by an empty form</a> when its file is imported or saved during an edit session.</p>
</div>
~~~

~~~{raw} html
<ul>
<li>Edit the <code data-fixed="">.frm</code> file for code. Leave the <code data-fixed="">.frx</code> alone: it is binary, vba-edit marks it read-only, and a damaged one breaks the form.</li>
<li>Design the form's layout in the VBA editor, then run <code data-fixed="">export</code> again so the files have it.</li>
</ul>
~~~

~~~{raw} html
<p>Access does not have UserForms; its forms are a different thing, and vba-edit <a href="apps.html#apps-access">exports only their code</a>.</p>
~~~

## Changing your mind

~~~{raw} html
<p>You can switch between the modes. When vba-edit sees that the header mode differs from the last export (it reads this from <code data-fixed="">vba_metadata.json</code>), it tells you, re-exports the modules and removes <code data-fixed="">.header</code> files that are no longer needed.</p>
~~~
