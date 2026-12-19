# Quickstart

~~~{raw} html
<p class="muted">This handbook documents vba-edit 0.5.1. To run exactly this release with uvx, use <code data-fixed="">uvx --from vba-edit==0.5.1 excel-vba --version</code> (replace <code data-fixed="">excel-vba</code> for another Office application). A plain <code data-fixed="">uvx</code> invocation may select a newer release.</p>
~~~

~~~{raw} html
<p class="lede">Five steps, about five minutes. At the end, saving a file in your editor changes the code in <span data-app-name="">Excel</span>, and your VBA is ready for Git.</p>
~~~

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
<span class="setup-hint">The commands below follow your choice. The terminal samples show Excel.</span>
</div>
~~~

(get)=
## Get the tool

You need Windows and a desktop version of Microsoft Office. Pick whichever way of running vba-edit suits you; all three give you the same commands.

~~~{raw} html
<div class="tabs">
<div aria-label="Ways to run vba-edit" class="tablist" role="tablist">
<button type="button">uvx, nothing to install</button>
<button type="button">pip</button>
<button type="button">Windows .exe</button>
</div>
<div class="tabpanel">
<p>If you have <a href="https://docs.astral.sh/uv/">uv</a>, prefix any command with <code data-fixed="">uvx</code>. It downloads the tool on first use and reuses that copy afterwards; <code data-fixed="">uvx excel-vba@latest</code> fetches a newer release.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>uvx excel-vba --help</pre>
</div>
<div class="tabpanel">
<p>With Python 3.10 or later, one package gives you all four tools.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>pip install vba-edit==0.5.1
<span class="p">PS&gt; </span>excel-vba --help</pre>
</div>
<div class="tabpanel">
<p>No Python at all: download <code data-fixed="">excel-vba.exe</code>, <code data-fixed="">word-vba.exe</code>, <code data-fixed="">powerpoint-vba.exe</code> or <code data-fixed="">access-vba.exe</code> from the <strong>Assets</strong> section of the <a href="https://github.com/markuskiller/vba-edit/releases/tag/v0.5.1">0.5.1 release</a> and run it from a terminal in its folder, with a leading <code data-fixed="">.\</code> as PowerShell requires.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>.\excel-vba.exe --help</pre>
<p class="muted">The executables are not code-signed, so Windows SmartScreen may warn on first start. The <a href="https://github.com/markuskiller/vba-edit/blob/v0.5.1/SECURITY_VERIFICATION.md">verification guide</a> shows how to check the SHA256 checksums.</p>
</div>
</div>
~~~

(trust)=
## Let Office share its VBA project

~~~{raw} html
<div data-only="excel word powerpoint">
<p>Office blocks programs from reading VBA code until you allow it. In <span data-app-name="">Excel</span>, tick one box:</p>
<p aria-label="Path in the Office menus" class="crumbs"><span>File</span><i>›</i><span>Options</span><i>›</i><span>Trust Center</span><i>›</i><span>Trust Center Settings…</span><i>›</i><span>Macro Settings</span><i>›</i><span>☑ Trust access to the VBA project object model</span></p>
<p>Then let the tool confirm it.</p>
</div>
~~~

~~~{raw} html
<div data-only="access" hidden="">
<p>Access has no "Trust access to the VBA project object model" checkbox. What it needs instead is a database it trusts: keep the file in a <strong>trusted location</strong> (File › Options › Trust Center › Trust Center Settings… › Trusted Locations) or enable its content when Access asks.</p>
<p>Then let the tool confirm it can reach the VBA project.</p>
</div>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Before you run the check: empty folder, <span data-app-name="">Excel</span> closed</p>
<p>The check creates a scratch file named <code data-fixed="">test</code> with your application's file type (<code data-fixed="">test.xlsm</code>, <code data-fixed="">test.docm</code>, <code data-fixed="">test.pptm</code>, <code data-fixed="">test.accdb</code>) in the current folder, replaces or deletes a file of that name that is already there, and closes <span data-app-name="">Excel</span> when it is done. So run it from an empty folder, with <span data-app-name="">Excel</span> closed.</p>
</div>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check</pre>
~~~

~~~{raw} html
<div class="term">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">check</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba check
Checking VBA Trust Access errors for MS Excel ...
Result of MS Excel VBA project model Trust Access check:
--&gt; VBA project model access is enabled (no further action needed)</pre>
</div>
~~~

~~~{raw} html
<p>If the last line says <em>enabled</em>, you are done here. <code>excel-vba check all</code> tests all four applications in one go.</p>
~~~

(edit)=
## Start an edit session

~~~{raw} html
<p>Open a terminal in the folder of your macro-enabled file and start <code>edit</code>. The sample here is a small budget <span data-app-noun="">workbook</span> with five modules.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src</pre>
~~~

~~~{raw} html
<div class="term">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">edit: start</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src
NOTE: Deleting a VBA module file will also delete it in the VBA editor!
Exported: ThisWorkbook
Exported: Sheet1
Exported: Reporting
Exported: Helpers
Exported: Invoice
Watching for changes in C:\Projects\budget\src...</pre>
</div>
~~~

~~~{raw} html
<p>Three things just happened: vba-edit opened the file in <span data-app-name="">Excel</span>, wrote every module to a file in <code data-fixed="">src</code>, and began watching that folder. The session keeps running until you stop it.</p>
~~~

~~~{raw} html
<div class="callout">
<p class="callout-title">Shorter still</p>
<p>Leave out <code data-fixed="">-f</code> and vba-edit uses the <span data-app-noun="">workbook</span> that is currently active in <span data-app-name="">Excel</span>. Leave out <code data-fixed="">--vba-directory</code> and the files land next to it.</p>
</div>
~~~

(save)=
## Edit, save, look

~~~{raw} html
<p>Open the <code data-fixed="">src</code> folder in your editor, change something in <code data-fixed="">Reporting.bas</code> and save. The terminal reports the change, and the module in the VBA editor has it too. New files become new modules.</p>
~~~

~~~{raw} html
<div class="term">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">edit: after a save</span></div>
<pre class="term-body" tabindex="0">Processing changes in Reporting.bas
Successfully processed: Reporting.bas</pre>
</div>
~~~

~~~{raw} html
<div class="split">
<div>
<div aria-label="Reporting.bas shown in a code editor" class="editor">
<div class="editor-tabs"><span class="on">Reporting.bas</span><span>Forecast.bas</span></div>
<pre><span class="ln"><span class="c">'@Folder("Reports")</span></span><span class="ln"><span class="k">Option Explicit</span></span><span class="ln"> </span><span class="ln"><span class="k">Public Sub</span> BuildMonthlyReport()</span><span class="ln">    <span class="k">Dim</span> total <span class="k">As Currency</span></span><span class="ln">    total = SumColumn(Sheet1.Range(<span class="s">"B2:B13"</span>))</span><span class="ln">    Sheet1.Range(<span class="s">"B14"</span>).Value = total</span><span class="ln hl">    MsgBox <span class="s">"Total spend: "</span> &amp; FormatMoney(total)</span><span class="ln"><span class="k">End Sub</span></span></pre>
</div>
<p class="muted">Your side: the file with line 8 changed (a code listing, not a screenshot).</p>
</div>
<figure>
<div class="shot"><button aria-label="Enlarge screenshot" type="button"><img alt="The VBA editor showing module Reporting with the edited MsgBox line" height="720" loading="lazy" src="_static/img/vbe-synced.png" width="1200"/></button></div>
<figcaption><b>Screenshot.</b> Office's side after the save: the VBA editor shows the new line. Taken on a German Office installation, hence the German menu names.</figcaption>
</figure>
</div>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">One direction</p>
<p>A plain <code data-fixed="">edit</code> session copies changes from your files into Office, not the other way round. Code you type into the VBA editor while it runs stays there until you <code data-fixed="">export</code> it. Deleting a module's file deletes that module in Office.</p>
</div>
~~~

(keep)=
## Stop, and keep the history

~~~{raw} html
<p>Press <kbd>Ctrl</kbd>+<kbd>C</kbd> in the terminal to end the session. The file stays open in <span data-app-name="">Excel</span>, already saved with your changes.</p>
~~~

~~~{raw} html
<div class="term">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">edit: stop</span></div>
<pre class="term-body" tabindex="0">^C
Stopping VBA editor...
VBA editor stopped.</pre>
</div>
~~~

Your VBA now exists as text, which makes it a normal citizen of Git. Commit the exported folder once, and every later change shows up as a readable diff.

~~~{raw} html
<div class="term">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">git: baseline, edit, diff</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; git init -q -b main
PS C:\Projects\budget&gt; git add src
PS C:\Projects\budget&gt; git commit -q -m "Baseline export of Budget.xlsm"</pre>
</div>
~~~

## Where next

~~~{raw} html
<div class="vba-next">
<a class="card" href="headers.html"><h3>Using UserForms or class attributes?</h3><p>Export with the header in the file, so that attributes and form layouts survive the round trip.</p><span class="card-cmd">--in-file-headers</span></a>
<a class="card" href="config.html"><h3>Tired of typing options?</h3><p>Put them in a config file. A small GUI writes it for you.</p><span class="card-cmd">excel-vba config-gen</span></a>
<a class="card" href="editor-setup.html"><h3>Set up your editor</h3><p>Two settings make VS Code read VBA files with the right encoding and syntax.</p><span class="card-cmd">"files.encoding": "windows1252"</span></a>
</div>
~~~
