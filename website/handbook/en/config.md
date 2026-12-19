# Config files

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
<p>Once a project has settled on its options, put them in a TOML file and pass it with <code data-fixed="">--conf</code> (or <code data-fixed="">--config</code>). The same file serves <code data-fixed="">edit</code>, <code data-fixed="">export</code>, <code data-fixed="">import</code> and <code data-fixed="">references</code>. The <a href="config-gen.html">Config Generator</a> writes it for you.</p>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Test a new config file with a harmless command</p>
<p>A config file that cannot be read, because it is missing or not valid TOML, does not stop the command in this version. It prints <em>Error loading configuration file</em> and then carries on with default settings, which can mean the active document and the folder next to it. Try a new file with <code data-fixed="">references list --conf FILE</code> first, and look for that message.</p>
</div>
~~~

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
file = <span class="s">"Budget.xlsm"</span>
vba_directory = <span class="s">"{file.name}-vba"</span>
in_file_headers = true
skip_empty = true</pre>
</div>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml</pre>
~~~

## Keys

~~~{raw} html
<p>Keys are the long option names with underscores instead of dashes. Switches take <code data-fixed="">true</code> or <code data-fixed="">false</code>.</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>[general]</th><th>Value</th><th>Same as</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">file</code></td><td>path</td><td><code data-fixed="">--file</code></td></tr>
<tr><td><code data-fixed="">vba_directory</code></td><td>path, placeholders allowed</td><td><code data-fixed="">--vba-directory</code></td></tr>
<tr><td><code data-fixed="">in_file_headers</code>, <code data-fixed="">save_headers</code></td><td>switch (one of the two)</td><td><a href="headers.html">header options</a></td></tr>
<tr><td><code data-fixed="">save_metadata</code></td><td>switch</td><td><code data-fixed="">--save-metadata</code></td></tr>
<tr><td><code data-fixed="">rubberduck_folders</code></td><td>switch</td><td><code data-fixed="">--rubberduck-folders</code></td></tr>
<tr><td><code data-fixed="">encoding</code></td><td>name, e.g. <code data-fixed="">"cp1252"</code></td><td><code data-fixed="">--encoding</code></td></tr>
<tr><td><code data-fixed="">detect_encoding</code></td><td>switch</td><td><code data-fixed="">--detect-encoding</code></td></tr>
<tr><td><code data-fixed="">with_references</code></td><td>switch</td><td><code data-fixed="">--with-references</code></td></tr>
<tr><td><code data-fixed="">skip_empty</code></td><td>switch</td><td><code data-fixed="">--skip-empty</code> (export, import)</td></tr>
<tr><td><code data-fixed="">keep_open</code>, <code data-fixed="">open_folder</code></td><td>switch</td><td><code data-fixed="">--keep-open</code> (export), <code data-fixed="">--open-folder</code></td></tr>
<tr><td><code data-fixed="">force_overwrite</code></td><td>switch</td><td><code data-fixed="">--force-overwrite</code></td></tr>
<tr><td><code data-fixed="">verbose</code>, <code data-fixed="">logfile</code></td><td>switch, path</td><td><code data-fixed="">--verbose</code>, <code data-fixed="">--logfile</code></td></tr>
<tr><td><code data-fixed="">no_color</code></td><td>switch</td><td>accepted, but without effect in this version; use <code data-fixed="">--no-color</code></td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>[references]</th><th>Value</th><th>Same as</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">refs_file</code></td><td>path</td><td><code data-fixed="">--refs-file</code> of the <code data-fixed="">references</code> commands</td></tr>
<tr><td><code data-fixed="">no_default</code>, <code data-fixed="">no_installed</code>, <code data-fixed="">no_custom</code></td><td>switch</td><td>the list and export filters</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>A key that does not apply to the command you run is ignored, so one file can hold export-only and edit-only settings side by side. The sections <code data-fixed="">[office]</code>, <code data-fixed="">[excel]</code>, <code data-fixed="">[word]</code>, <code data-fixed="">[access]</code> and <code data-fixed="">[powerpoint]</code> are reserved for later use.</p>
~~~

(placeholders)=
## Placeholders

~~~{raw} html
<p><code data-fixed="">vba_directory</code> and <code data-fixed="">logfile</code> may contain placeholders, in the config file and on the command line alike. <code data-fixed="">file</code> takes none.</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Placeholder</th><th>Becomes</th><th>For <code data-fixed="">C:\Projects\budget\Budget.xlsm</code></th></tr></thead>
<tbody>
<tr><td><code data-fixed="">{file.name}</code></td><td>document name without extension</td><td><code data-fixed="">Budget</code></td></tr>
<tr><td><code data-fixed="">{file.fullname}</code></td><td>document name with extension</td><td><code data-fixed="">Budget.xlsm</code></td></tr>
<tr><td><code data-fixed="">{file.path}</code></td><td>folder of the document</td><td><code data-fixed="">C:\Projects\budget</code></td></tr>
<tr><td><code data-fixed="">{file.vbaproject}</code></td><td>name of the VBA project (folder only)</td><td><code data-fixed="">VBAProject</code></td></tr>
<tr><td><code data-fixed="">{config.path}</code></td><td>folder of the config file</td><td></td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<pre data-fixed=""><span class="k">[general]</span>
file = <span class="s">"C:/Projects/budget/Budget.xlsm"</span>
vba_directory = <span class="s">"{file.path}/{file.name}-vba"</span>   <span class="c"># C:/Projects/budget/Budget-vba</span></pre>
~~~

~~~{raw} html
<p>The <code data-fixed="">{file.…}</code> placeholders need to know the document, so give it with <code data-fixed="">file</code> or <code data-fixed="">--file</code> when you use them.</p>
~~~

## Paths

~~~{raw} html
<ul>
<li>A relative <code data-fixed="">file</code> or <code data-fixed="">vba_directory</code> is taken from the directory you run the command in, not from where the config file lies. The simplest habit is to keep the config file in the project root and run commands from there.</li>
<li>To tie the folder to the config file wherever you run from, start it with <code data-fixed="">{config.path}</code>: <code data-fixed="">vba_directory = "{config.path}/src"</code>. <code data-fixed="">file</code> cannot use placeholders in this version; give it as an absolute path if commands are run from different directories.</li>
<li>With a relative <code data-fixed="">file</code>, <code data-fixed="">{file.path}</code> is worked out from the folder of the config file, although the document is opened relative to the directory you run the command in. Run from the folder of the config file, or use an absolute <code data-fixed="">file</code>, when you use <code data-fixed="">{file.path}</code>.</li>
<li>In double-quoted TOML strings a backslash is an escape character. Write Windows paths with forward slashes, with doubled backslashes, or in single quotes: <code data-fixed="">'C:\Projects\budget'</code>.</li>
</ul>
~~~

## Command line beats config

Anything you type on the command line overrides the file for that run. That includes switching header mode.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml --vba-directory build/vba   <span class="c"># another folder, this once</span>
<span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml --save-headers             <span class="c"># although the file says in_file_headers</span></pre>
~~~
