# Rubberduck folders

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
<li>It works both ways for standard modules, document modules and classes without a header in the file: when such a file sits in a subfolder, <code data-fixed="">import</code> and <code data-fixed="">edit</code> write the matching annotation into the module, replacing one that names another folder. Moving the file to another folder is how you move the module. The file itself is not rewritten; the next <code data-fixed="">export</code> brings the new annotation into it.</li>
<li>A UserForm, and a class with a header in the file, is imported with the annotation that is in the file, not with the folder the file is in. To move one of those, change the annotation.</li>
<li>Use the option consistently. A folder exported with it should be imported and edited with it, because it also tells vba-edit to look into subfolders.</li>
</ul>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Two rough edges in 0.5.1</p>
<ul>
<li><strong>UserForms.</strong> A form with a <code data-fixed="">'@Folder</code> annotation is exported with its <code data-fixed="">.frm</code> in the subfolder and its <code data-fixed="">.frx</code> in the root of the VBA folder, and the import of such a form is not reliable. Leave UserForms without a folder annotation in this version.</li>
<li><strong>Start of an edit session.</strong> <code data-fixed="">edit --rubberduck-folders</code> exports every module that lives in a subfolder again when it starts, and so overwrites those files with what is in the document. If you changed files while no session was running, run <code data-fixed="">import --rubberduck-folders</code> before you start <code data-fixed="">edit</code>.</li>
</ul>
</div>
~~~
