# config-gen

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
<p>Opens the Config Generator, a small window for building a <a href="config.html">config file</a> without writing TOML by hand. It is part of the normal install.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba config-gen</pre>
~~~

~~~{raw} html
<ul>
<li>The <strong>General</strong> tab has the document and folder pickers, the header mode, the encoding, and switches for the remaining options.</li>
<li>The <strong>References</strong> tab has the references file and its filters.</li>
<li>The <strong>TOML Preview</strong> updates as you click. <strong>Open Config…</strong> loads an existing file into the form; <strong>Save Config…</strong> writes it.</li>
</ul>
~~~

Each tool opens the generator for its own application, so the file picker shows the right file types and Excel gets its extra xlwings switch.
