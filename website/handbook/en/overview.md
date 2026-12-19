# Overview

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

vba-edit is a set of command-line tools for Windows that move VBA code between an Office file and a folder of text files. There is one tool per application, and they all work the same way:

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Tool</th><th>Application</th><th>Typical files</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">excel-vba</code></td><td>Excel</td><td><code data-fixed="">.xlsm</code> <code data-fixed="">.xlsb</code> <code data-fixed="">.xls</code></td></tr>
<tr><td><code data-fixed="">word-vba</code></td><td>Word</td><td><code data-fixed="">.docm</code></td></tr>
<tr><td><code data-fixed="">powerpoint-vba</code></td><td>PowerPoint</td><td><code data-fixed="">.pptm</code></td></tr>
<tr><td><code data-fixed="">access-vba</code></td><td>Access</td><td><code data-fixed="">.accdb</code> <code data-fixed="">.mdb</code></td></tr>
</tbody>
</table></div>
~~~

Each tool has the same six commands:

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Command</th><th>What it does</th></tr></thead>
<tbody>
<tr><td><a href="edit.html"><code data-fixed="">edit</code></a></td><td>Exports the code, then watches the folder and copies every saved change into Office until you stop it.</td></tr>
<tr><td><a href="export.html"><code data-fixed="">export</code></a></td><td>Writes all modules to files, once.</td></tr>
<tr><td><a href="import.html"><code data-fixed="">import</code></a></td><td>Reads the files and updates the modules in the document, once.</td></tr>
<tr><td><a href="check.html"><code data-fixed="">check</code></a></td><td>Tests whether Office lets programs reach the VBA project.</td></tr>
<tr><td><a href="config-gen.html"><code data-fixed="">config-gen</code></a></td><td>Opens a window that builds a config file.</td></tr>
<tr><td><a href="references.html"><code data-fixed="">references</code></a></td><td>Lists, validates, exports and restores library references.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Every command explains itself with <code>excel-vba &lt;command&gt; --help</code>.</p>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Beta software</p>
<p>vba-edit writes into your Office files. Keep a backup of anything important, keep the exported code in version control, and run <code data-fixed="">export</code> again after you change a form layout or module properties in Office.</p>
</div>
~~~
