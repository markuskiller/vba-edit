# Share one setup across the team

~~~{raw} html
<p class="who">Several people work on the same VBA project</p>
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

Two small files in the repository make every checkout behave the same: one for vba-edit's options, one for the project's library references.

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
file = <span class="s">"Budget.xlsm"</span>
vba_directory = <span class="s">"src"</span>
in_file_headers = true</pre>
</div>
~~~

The paths are relative, so the file works wherever the repository is cloned. Relative paths are taken from the directory a command is run in, so everyone runs the same short commands from the repository root.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import --conf vba-config.toml     <span class="c"># after pulling: bring the <span data-app-noun="">workbook</span> up to date</span>
<span class="p">PS&gt; </span>excel-vba edit --conf vba-config.toml       <span class="c"># while working</span></pre>
~~~

~~~{raw} html
<p>The references travel in a file of their own. Whoever adds a library exports the list and commits it; everyone else imports it after pulling. Save and close the <span data-app-noun="">workbook</span> before running these, because they <a href="references.html">close it without saving</a>.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references export -f Budget.xlsm -r refs.toml --no-default
<span class="p">PS&gt; </span>excel-vba references import -f Budget.xlsm -r refs.toml
<span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm   <span class="c"># is every library there on this machine?</span></pre>
~~~

~~~{raw} html
<p>A new colleague no longer has to tick the right boxes under <em>Tools › References</em> by hand.</p>
~~~
