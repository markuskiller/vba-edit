# Share one setup across the team

~~~{raw} html
<p class="who">Several people work on the same VBA project</p>
~~~

<!-- setup -->

Two small files in the repository make every checkout behave the same: one for vba-edit's options, one for the project's library references.

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
file = <span class="s">"Budget.xlsm"</span>
vba_directory = <span class="s">"src"</span>
in_file_headers = true
rubberduck_folders = true
with_references = true</pre>
</div>
~~~

~~~{raw} html
<p>The paths are relative, so the file works wherever the repository is cloned. Relative paths are taken from the directory a command is run in, so everyone runs the same short commands from the repository root. (To run them from any directory, anchor both paths with <a href="config.html#placeholders"><code data-fixed="">{config.path}</code></a>.)</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import --conf vba-config.toml     <span class="c"># after pulling: bring the <span data-app-noun="">workbook</span> up to date</span>
<span class="p">PS&gt; </span>excel-vba edit --conf vba-config.toml       <span class="c"># while working</span>
<span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm <span class="c"># is every library there on this machine?</span></pre>
~~~

~~~{raw} html
<p>With <code data-fixed="">with_references</code> switched on, the references travel in <code data-fixed="">src\<span data-doc-stem="">Budget</span>_refs.toml</code> and are restored on import. A new colleague no longer has to tick the right boxes under <em>Tools › References</em> by hand.</p>
~~~
