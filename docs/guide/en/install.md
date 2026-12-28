# Install

<!-- setup -->

~~~{raw} html
<p>You need Windows and a desktop installation of your Office application. For uvx or pip, use Python 3.11 or later. See the <a href="versions.html#upgrade-config">upgrade guide</a> if you use Python 3.10.</p>
~~~

~~~{raw} html
<p>The tabs show how to get the <strong>latest stable release</strong>. To match this documentation, see <a href="install.html#install-version">the version-specific instructions</a>.</p>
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
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>pip install -U vba-edit</pre>
<p>The optional <a href="apps.html#apps-excel">xlwings wrapper</a> for Excel needs xlwings as well: <code data-fixed="">pip install -U "vba-edit[all]"</code>.</p>
</div>
<div class="tabpanel">
<p>Standalone executables need no Python. Download them from the <strong>Assets</strong> section of the <a href="https://github.com/markuskiller/vba-edit/releases/latest">latest release</a>: <code data-fixed="">excel-vba.exe</code>, <code data-fixed="">word-vba.exe</code>, <code data-fixed="">powerpoint-vba.exe</code>, <code data-fixed="">access-vba.exe</code>.</p>
<p>The Windows downloads omit the optional xlwings package. To use <code data-fixed="">--xlwings</code> in Excel, install <code data-fixed="">vba-edit[all]</code> in a Python environment.</p>
<p>Open a terminal in the folder you saved them to and start them with a leading <code data-fixed="">.\</code>, because PowerShell does not run a program from the current folder otherwise. To call them from any folder, add that folder to your <code data-fixed="">PATH</code> and leave the <code data-fixed="">.\</code> out.</p>
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>.\excel-vba.exe --version</pre>
<p>The executables are not code-signed. Windows SmartScreen and some antivirus products warn about unsigned programs; the <a href="https://github.com/markuskiller/vba-edit/blob/main/SECURITY_VERIFICATION.md">verification guide</a> explains how to check the published SHA256 checksums and build attestations, and <a href="https://github.com/markuskiller/vba-edit/issues/24">issue 24</a> has the background.</p>
<p>To see which Python dependencies the Windows build used, download <code data-fixed="">SBOM.txt</code> from the same release. It lists the dependency versions and the build commit.</p>
</div>
</div>
~~~

(install-version)=
## Run a specific version

~~~{raw} html
<p>Choose a version from the <a href="https://github.com/markuskiller/vba-edit/releases">release list</a>. After installation, check the version with <code>excel-vba --version</code>.</p>
~~~
