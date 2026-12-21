# Rubberduck folders

<!-- setup -->

~~~{raw} html
<p>The VBA editor shows modules in one flat list. The <a href="https://rubberduckvba.com/">Rubberduck</a> add-in introduced a convention to organise them: a comment at the top of a module names its folder.</p>
~~~

~~~{raw} html
<pre data-fixed=""><span class="c">'@Folder("Domain.Billing")</span>
<span class="k">Option Explicit</span></pre>
~~~

~~~{raw} html
<p>With <code data-fixed="">--rubberduck-folders</code>, vba-edit turns that convention into real directories. Dots separate levels, so the module above is written to <code data-fixed="">Domain\Billing\</code> inside your VBA folder. Modules without the annotation stay in the root. You do not need Rubberduck installed.</p>
~~~

~~~{raw} html
<p>If you see <em>Unsafe @Folder annotation</em> or <em>@Folder resolves outside the VBA directory</em>, use a relative folder such as <code data-fixed="">Domain.Billing</code>. Check for absolute paths, parent directory references and redirected folders. For <em>Unsafe component name</em>, rename the module in Office to a valid Windows filename. Export skips the affected module and returns 1 after processing the others.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --rubberduck-folders --in-file-headers</pre>
~~~

~~~{raw} html
<div class="tree"><span class="d">src\</span>
├── <span class="d">Domain\</span>
│   └── Invoice.cls        <span class="n">'@Folder("Domain")</span>
├── <span class="d">Reports\</span>
│   └── Reporting.bas      <span class="n">'@Folder("Reports")</span>
├── <span class="d">Shared\</span>
│   └── Helpers.bas        <span class="n">'@Folder("Shared")</span>
├── Sheet1.cls             <span class="n">no annotation</span>
└── ThisWorkbook.cls       <span class="n">no annotation</span></div>
~~~

~~~{raw} html
<ul>
<li>The annotation is recognised as <code data-fixed="">'@Folder("A.B")</code> or <code data-fixed="">'@Folder "A.B"</code>, in any letter case, among the comment lines at the top of the module. The name must be in quotes.</li>
<li>It works both ways: when a file sits in a subfolder, <code data-fixed="">import</code> and <code data-fixed="">edit</code> write the matching annotation into the module, replacing one that names another folder. Moving a file to another folder is how you move a module. The file itself is not rewritten; the next <code data-fixed="">export</code> brings the new annotation into it.</li>
<li>A UserForm's <code data-fixed="">.frx</code> travels with its <code data-fixed="">.frm</code> into the folder.</li>
<li>Use the option consistently. A folder exported with it should be imported and edited with it, because it also tells vba-edit to look into subfolders.</li>
</ul>
~~~
