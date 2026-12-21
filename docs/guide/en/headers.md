# Headers and UserForms

~~~{raw} html
<p>Every VBA module carries a header that the VBA editor hides from you: a version line, sometimes a <code data-fixed="">BEGIN … END</code> block, and <code data-fixed="">Attribute VB_…</code> lines. For a standard module the header says little. For a class it holds settings such as <code data-fixed="">VB_PredeclaredId</code>, and for a UserForm it holds the whole link to its layout. You choose where that header goes:</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Option</th><th>Code file contains</th><th>Header goes to</th><th>Good for</th></tr></thead>
<tbody>
<tr><td><em>none</em> (default)</td><td>code only</td><td>nowhere</td><td>Projects with only standard modules and simple classes.</td></tr>
<tr><td><code data-fixed="">--save-headers</code></td><td>code only</td><td><code data-fixed="">Name.header</code></td><td>Clean code files, with headers kept out of sight.</td></tr>
<tr><td><code data-fixed="">--in-file-headers</code></td><td>header + code</td><td>the same file</td><td>Complete, self-contained modules. The natural choice for Git and for <a href="bidirectional.html">bidirectional editing</a>.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>The two options exclude each other. With <code data-fixed="">--in-file-headers</code>, a class module file looks like this:</p>
~~~

~~~{raw} html
<div class="term" data-cast="headers">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">export with headers in the files, sorted into folders</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers --rubberduck-folders
PS C:\Projects\budget&gt; Get-ChildItem src -Recurse -Name -File
PS C:\Projects\budget&gt; Get-Content src\Domain\Invoice.cls -TotalCount 12</pre>
</div>
~~~

## UserForms need one of the two

~~~{raw} html
<p>A form without its header cannot be rebuilt. If a project contains UserForms and you give no header option, <code data-fixed="">export</code> and <code data-fixed="">edit</code> stop with an error that asks you to add <code data-fixed="">--in-file-headers</code> or <code data-fixed="">--save-headers</code>.</p>
~~~

~~~{raw} html
<ul>
<li>Edit the <code data-fixed="">.frm</code> file for code. Leave the <code data-fixed="">.frx</code> alone: it is binary, vba-edit marks it read-only, and a damaged one breaks the form.</li>
<li>Design the form's layout in the VBA editor, then run <code data-fixed="">export</code> again so the files have it.</li>
</ul>
~~~

~~~{raw} html
<p>Access does not have UserForms; its forms are a different thing, and vba-edit handles <a href="apps.html#apps-access">only their code</a>.</p>
~~~

## Changing your mind

~~~{raw} html
<p>You can switch between the modes. When vba-edit sees that the header mode differs from the last export (it reads this from <code data-fixed="">vba_metadata.json</code>), it re-exports the modules and removes <code data-fixed="">.header</code> files that are no longer needed. With a <a href="filter.html">module filter</a>, the <code data-fixed="">.header</code> files of modules outside the filter stay where they are, since their code files still need them. <code data-fixed="">import</code> does not care which mode produced the files: it finds the header wherever it is, and both modes bring a module back with the same attributes.</p>
~~~
