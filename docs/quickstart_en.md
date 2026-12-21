# Quickstart

~~~{raw} html
<p class="lede">Five steps, about five minutes. At the end, saving a file in your editor changes the code in <span data-app-name="">Excel</span>, and your VBA is ready for Git.</p>
~~~

<!-- setup -->

(get)=
## Get the tool

~~~{raw} html
<p>You need Windows and a desktop version of Microsoft Office. The tabs below show how to get the <strong>latest stable release</strong>. To follow this quickstart exactly, use the <a href="install.html#install-version">instructions for vba-edit<!-- edition --></a>.</p>
~~~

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
<p>With Python 3.11 or later, one package gives you all four tools.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>pip install -U vba-edit
<span class="p">PS&gt; </span>excel-vba --help</pre>
</div>
<div class="tabpanel">
<p>No Python at all: download <code data-fixed="">excel-vba.exe</code>, <code data-fixed="">word-vba.exe</code>, <code data-fixed="">powerpoint-vba.exe</code> or <code data-fixed="">access-vba.exe</code> from the <strong>Assets</strong> section of the <a href="https://github.com/markuskiller/vba-edit/releases/latest">latest release</a> and run it from a terminal in its folder, with a leading <code data-fixed="">.\</code> as PowerShell requires.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>.\excel-vba.exe --help</pre>
<p class="muted">The executables are not code-signed, so Windows SmartScreen may warn on first start. The <a href="https://github.com/markuskiller/vba-edit/blob/main/SECURITY_VERIFICATION.md">verification guide</a> shows how to check the SHA256 checksums.</p>
</div>
</div>
~~~

(trust)=
## Let Office share its VBA project

~~~{raw} html
<div data-only="excel word powerpoint">
<p>Office blocks programs from reading VBA code until you allow it. In <span data-app-name="">Excel</span>, tick one box:</p>
<p aria-label="Path in the Office menus" class="crumbs"><span>File</span><i>›</i><span>Options</span><i>›</i><span>Trust Center</span><i>›</i><span>Trust Center Settings…</span><i>›</i><span>Macro Settings</span><i>›</i><span>☑ Trust access to the VBA project object model</span></p>
</div>
~~~

~~~{raw} html
<div data-only="access" hidden="">
<p>Access has no "Trust access to the VBA project object model" checkbox. What it needs instead is a database it trusts: keep the file in a <strong>trusted location</strong> (File › Options › Trust Center › Trust Center Settings… › Trusted Locations) or enable its content when Access asks.</p>
</div>
~~~

~~~{raw} html
<p>Run <code>excel-vba --version</code> first. In 0.5.1 through 0.6.0a4, <a href="versions.html#after-a4"><code data-fixed="">check</code> can overwrite files and close <span data-app-name="">Excel</span></a>.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check</pre>
~~~

~~~{raw} html
<div class="term" data-cast="check">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">check</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba check</pre>
</div>
~~~

~~~{raw} html
<p>If the last line says <em>enabled</em>, you are done here. <code>excel-vba check all</code> tests all four applications in one go.</p>
~~~

(edit)=
## Start an edit session

~~~{raw} html
<p>Back up your macro-enabled file. Open a terminal in a fresh folder containing a trusted copy and replace the sample filename below with yours. For <a href="headers.html">UserForms or custom class attributes</a>, add <code data-fixed="">--in-file-headers</code> to <code data-fixed="">edit</code> and <code data-fixed="">export</code> from the first run.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src</pre>
~~~

~~~{raw} html
<div class="term" data-cast="edit" data-running="" data-steps="0-2">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">edit: start</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src</pre>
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
<p>Open <code data-fixed="">src</code> in your editor. Add a comment to a <code data-fixed="">.bas</code> or <code data-fixed="">.cls</code> file and save. Look for <code data-fixed="">Successfully processed</code> in the terminal, then press <kbd>Alt</kbd>+<kbd>F11</kbd> in <span data-app-name="">Excel</span> to see the change. The recording shows an edit to <code data-fixed="">Reporting.bas</code> and the creation of a new module.</p>
~~~

~~~{raw} html
<div class="term" data-cast="edit" data-running="" data-steps="2-6">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">edit: two saves later</span></div>
<pre class="term-body" tabindex="0">1 change detected
Processing changes in Reporting.bas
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
<p>A plain <code data-fixed="">edit</code> session copies changes from your files into Office, not the other way round. Code you type into the VBA editor while it runs stays there until you <code data-fixed="">export</code> it. Deleting a module's file deletes that module in Office. If you want both directions, the guide covers the experimental <a href="bidirectional.html"><code data-fixed="">--bidirectional</code></a> mode.</p>
</div>
~~~

(keep)=
## Stop, and keep the history

~~~{raw} html
<p>Press <kbd>Ctrl</kbd>+<kbd>C</kbd> in the terminal to end the session. The file stays open in <span data-app-name="">Excel</span>, already saved with your changes.</p>
~~~

~~~{raw} html
<p>For OneDrive or SharePoint, use the <a href="versions.html#upgrade-documents">local synced path</a> and select <strong>Always keep on this device</strong> for the VBA folder.</p>
~~~

~~~{raw} html
<div class="term" data-cast="edit" data-steps="6-8">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">edit: stop</span></div>
<pre class="term-body" tabindex="0">^C
Stopping VBA editor...
VBA editor stopped.</pre>
</div>
~~~

Your VBA now exists as text, which makes it a normal citizen of Git. Commit the exported folder once, and every later change shows up as a readable diff.

~~~{raw} html
<div class="term" data-cast="git" data-steps="2">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">git: baseline, edit, diff</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; git init -q -b main
PS C:\Projects\budget&gt; git add src
PS C:\Projects\budget&gt; git commit -q -m "Baseline export of Budget.xlsm"</pre>
</div>
~~~

## Where next

~~~{raw} html
<div class="vba-next">
<a class="card" href="headers.html"><h3>Using UserForms or class attributes?</h3><p>Add a header option before you export forms, so their layout survives the round trip.</p><span class="card-cmd">--in-file-headers</span></a>
<a class="card" href="config.html"><h3>Tired of typing options?</h3><p>Put them in a config file. A small GUI writes it for you.</p><span class="card-cmd">excel-vba config-gen</span></a>
<a class="card" href="editor-setup.html"><h3>Set up your editor</h3><p>Two settings make VS Code read VBA files with the right encoding and syntax.</p><span class="card-cmd">"files.encoding": "windows1252"</span></a>
</div>
~~~
