# Config files

<!-- setup -->

~~~{raw} html
<p>Once a project has settled on its options, put them in a TOML file and pass it with <code data-fixed="">--conf</code> (or <code data-fixed="">--config</code>). The same file serves <code data-fixed="">edit</code>, <code data-fixed="">export</code>, <code data-fixed="">import</code> and <code data-fixed="">references</code>. The <a href="config-gen.html">Config Generator</a> writes it for you.</p>
~~~

A config file that cannot be read, because it is missing or not valid TOML, stops the command before any document is touched. The message names the problem and, for a syntax error, the line.

~~~{raw} html
<p>For an existing project, <a href="versions.html#upgrade-config">check your paths and shared settings</a> before the first run.</p>
~~~

~~~{raw} html
<div class="term" data-cast="config">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">a config file at work</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; Get-Content vba-config.toml
PS C:\Projects\budget&gt; excel-vba export --conf vba-config.toml</pre>
</div>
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
<tr><td><code data-fixed="">include</code>, <code data-fixed="">exclude</code></td><td>list of patterns</td><td><a href="filter.html">module filter</a></td></tr>
<tr><td><code data-fixed="">encoding</code></td><td>name, e.g. <code data-fixed="">"cp1252"</code></td><td><code data-fixed="">--encoding</code></td></tr>
<tr><td><code data-fixed="">detect_encoding</code></td><td>switch</td><td><code data-fixed="">--detect-encoding</code></td></tr>
<tr><td><code data-fixed="">with_references</code></td><td>switch</td><td><code data-fixed="">--with-references</code></td></tr>
<tr><td><code data-fixed="">bidirectional</code></td><td>switch</td><td><code data-fixed="">--bidirectional</code> (edit)</td></tr>
<tr><td><code data-fixed="">xlwings</code></td><td>switch</td><td><code data-fixed="">--xlwings</code> (Excel with Python)</td></tr>
<tr><td><code data-fixed="">skip_empty</code></td><td>switch</td><td><code data-fixed="">--skip-empty</code> (export, import)</td></tr>
<tr><td><code data-fixed="">keep_open</code>, <code data-fixed="">open_folder</code></td><td>switch</td><td><code data-fixed="">--keep-open</code> (export), <code data-fixed="">--open-folder</code></td></tr>
<tr><td><code data-fixed="">force_overwrite</code></td><td>switch</td><td><code data-fixed="">--force-overwrite</code></td></tr>
<tr><td><code data-fixed="">verbose</code>, <code data-fixed="">logfile</code></td><td>switch, path</td><td><code data-fixed="">--verbose</code>, <code data-fixed="">--logfile</code></td></tr>
<tr><td><code data-fixed="">no_color</code></td><td>switch</td><td><code data-fixed="">--no-color</code></td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>[references]</th><th>Value</th><th>Same as</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">refs_file</code></td><td>path</td><td><code data-fixed="">--refs-file</code> of the <code data-fixed="">references</code> commands</td></tr>
<tr><td><code data-fixed="">force_overwrite</code></td><td>switch</td><td><code data-fixed="">--force-overwrite</code> for reference sync only</td></tr>
<tr><td><code data-fixed="">no_default</code>, <code data-fixed="">no_installed</code>, <code data-fixed="">no_custom</code></td><td>switch</td><td>the list and export filters</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Put options under <code data-fixed="">[general]</code> or <code data-fixed="">[references]</code>. An empty file, top-level option, unknown table or key, or invalid value type stops the command before it opens a document. Use unquoted booleans. You can keep valid options for several commands in one file. Each command applies only the options it supports.</p>
~~~

(placeholders)=
## Placeholders

~~~{raw} html
<p><code data-fixed="">vba_directory</code>, <code data-fixed="">refs_file</code> and <code data-fixed="">logfile</code> may contain placeholders, in the config file and on the command line alike. <code data-fixed="">file</code> accepts one of them, <code data-fixed="">{config.path}</code>.</p>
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
<p>The <code data-fixed="">{file.…}</code> placeholders use the document specified by <code data-fixed="">--file</code> or <code data-fixed="">file</code>. If neither is given, they use the active document. Use <code data-fixed="">{file.vbaproject}</code> only in the VBA directory.</p>
~~~

## Paths

~~~{raw} html
<ul>
<li>A relative <code data-fixed="">file</code> or <code data-fixed="">vba_directory</code> is taken from the directory you run the command in, not from where the config file lies. The simplest habit is to keep the config file in the project root and run commands from there.</li>
<li>To tie a path to the config file wherever you run from, start it with <code data-fixed="">{config.path}</code>: <code data-fixed="">file = "{config.path}/Budget.xlsm"</code>, <code data-fixed="">vba_directory = "{config.path}/src"</code>.</li>
<li>In double-quoted TOML strings a backslash is an escape character. Write Windows paths with forward slashes, with doubled backslashes, or in single quotes: <code data-fixed="">'C:\Projects\budget'</code>.</li>
</ul>
~~~

## Command line beats config

Anything you type on the command line overrides the file for that run. That includes switching header mode, and pattern lists, which replace the ones in the file.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml --vba-directory build/vba   <span class="c"># another folder, this once</span>
<span class="p">PS&gt; </span>excel-vba export --conf vba-config.toml --save-headers             <span class="c"># although the file says in_file_headers</span></pre>
~~~
