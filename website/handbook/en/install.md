# Install

~~~{raw} html
<p class="muted">This handbook documents vba-edit 0.5.1. To run exactly this release with uvx, use <code data-fixed="">uvx --from vba-edit==0.5.1 excel-vba --version</code> (replace <code data-fixed="">excel-vba</code> for another Office application). A plain <code data-fixed="">uvx</code> invocation may select a newer release.</p>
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

~~~{raw} html
<p><strong>Requirements:</strong> Windows, and a desktop installation of the Office application you want to work with. The Python routes need Python 3.10 or later.</p>
~~~

~~~{raw} html
<div class="tabs">
<div aria-label="Ways to run vba-edit" class="tablist" role="tablist">
<button type="button">uvx</button>
<button type="button">pip</button>
<button type="button">Windows .exe</button>
</div>
<div class="tabpanel">
<p>With <a href="https://docs.astral.sh/uv/">uv</a> installed, <code data-fixed="">uvx</code> runs a tool without installing it. This is the quickest way to try vba-edit.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>uvx excel-vba edit -f Budget.xlsm
<span class="p">PS&gt; </span>uvx word-vba export -f Letter.docm</pre>
<p>The first run downloads the latest stable release. Later runs reuse that copy, so a new release does not arrive by itself: add <code data-fixed="">@latest</code> to fetch it, and ask for the version when in doubt.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>uvx excel-vba@latest --version    <span class="c"># fetch the newest release and show its number</span>
<span class="p">PS&gt; </span>uvx excel-vba --version           <span class="c"># the copy that plain uvx runs</span></pre>
<p class="muted">If you have installed a tool with <code data-fixed="">uv tool install</code>, <code data-fixed="">uvx</code> runs that installed version instead; <code data-fixed="">uv tool upgrade</code> updates it.</p>
</div>
<div class="tabpanel">
<p>One package installs all four tools into your Python environment.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>pip install vba-edit==0.5.1</pre>
<p>That installs the newest stable release. For exactly the version these pages describe:</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>pip install vba-edit==0.5.1</pre>
<p>The optional <a href="apps.html#apps-excel">xlwings wrapper</a> for Excel needs xlwings as well: <code data-fixed="">pip install "vba-edit[all]==0.5.1"</code>.</p>
</div>
<div class="tabpanel">
<p>Standalone executables need no Python. Download them from the <strong>Assets</strong> section of the <a href="https://github.com/markuskiller/vba-edit/releases/tag/v0.5.1">0.5.1 release</a>: <code data-fixed="">excel-vba.exe</code>, <code data-fixed="">word-vba.exe</code>, <code data-fixed="">powerpoint-vba.exe</code>, <code data-fixed="">access-vba.exe</code>.</p>
<p>Open a terminal in the folder you saved them to and start them with a leading <code data-fixed="">.\</code>, because PowerShell does not run a program from the current folder otherwise. To call them from any folder, add that folder to your <code data-fixed="">PATH</code> and leave the <code data-fixed="">.\</code> out.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>.\excel-vba.exe --version</pre>
<p>The executables are not code-signed. Windows SmartScreen and some antivirus products warn about unsigned programs; the <a href="https://github.com/markuskiller/vba-edit/blob/v0.5.1/SECURITY_VERIFICATION.md">verification guide</a> explains how to check the published SHA256 checksums and build attestations, and <a href="https://github.com/markuskiller/vba-edit/issues/24">issue 24</a> has the background.</p>
</div>
</div>
~~~

~~~{raw} html
<p class="muted">These pages describe version 0.5.1. <code>excel-vba --version</code> shows which version you have; if it is a later one, choose it in the version menu at the top of the page.</p>
~~~
