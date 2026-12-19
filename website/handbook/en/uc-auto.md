# Scripts and automation

~~~{raw} html
<p class="who">You want this in a script</p>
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
<span class="setup-hint">Commands follow your choice. Terminal samples show Excel.</span>
</div>
~~~

The commands are built to run unattended on a Windows machine that has Office installed.

~~~{raw} html
<div class="callout warn"><p>Save and close the document first. In 0.5.1, export can discard unsaved changes. Back up the source folder before using <code data-fixed="">--force-overwrite</code>.</p></div>
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers --force-overwrite --no-color
<span class="p">PS&gt; </span>git diff --quiet -- src; if ($LASTEXITCODE -ne 0) { Write-Host "Workbook and repository differ" }</pre>
<div data-only="excel word powerpoint">
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm; if ($LASTEXITCODE -ne 0) { throw "Broken references" }</pre>
</div>
<div class="callout warn" data-only="access" hidden=""><p>In 0.5.1, the <code data-fixed="">references</code> commands do not work in Access. Check references in the VBA editor.</p></div>
~~~

~~~{raw} html
<ul>
<li><code data-fixed="">--force-overwrite</code> answers the prompts, <code data-fixed="">--no-color</code> keeps logs clean, <code data-fixed="">--logfile</code> keeps the details.</li>
<li>Exit codes are of limited use in this version: <code data-fixed="">references validate</code> exits with 1 for broken references, and every command does when it cannot run at all, but <code data-fixed="">export</code> and <code data-fixed="">import</code> exit with 0 even if single modules failed. Let the script search the output or the log for <code data-fixed="">Failed to</code>.</li>
<li>Hosted CI runners rarely have Office, so this is for your own build machine or a scheduled task. Office automation needs a logged-in desktop session.</li>
</ul>
~~~

The export-then-diff line is a cheap way to catch the classic problem: someone changed the macro in the workbook and never told the repository.
