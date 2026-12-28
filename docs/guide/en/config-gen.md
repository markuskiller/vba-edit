# config-gen

<!-- setup -->

~~~{raw} html
<p>Opens the Config Generator, a small window for building a <a href="config.html">config file</a> without writing TOML by hand. It is part of the normal install.</p>
<p>For Python installations, the generator uses Tkinter. If it is missing, modify your Python installation and enable Tcl/Tk and IDLE. The Windows executables include Tk.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba config-gen</pre>
~~~

~~~{raw} html
<figure>
<div class="shot"><button aria-label="Enlarge screenshot" type="button"><img alt="Excel Config Generator showing file paths, headers, encoding, behavior options and module filters above the TOML preview" height="1338" loading="lazy" src="_static/img/config-gen.png" width="1200"/></button></div>
<figcaption><b>Screenshot.</b> The Config Generator started with <code data-fixed="">excel-vba config-gen</code>, with a sample configuration loaded. The lower pane shows the TOML that will be saved.</figcaption>
</figure>
~~~

~~~{raw} html
<ul>
<li>The <strong>General</strong> tab has the document and folder pickers, the header mode, the encoding, checkboxes for the remaining options, and fields for include and exclude patterns.</li>
<li>The <strong>References</strong> tab has the references file and its filters.</li>
<li>The <strong>TOML Preview</strong> updates as you click. <strong>Open Config…</strong> loads an existing file into the form; <strong>Save Config…</strong> writes it.</li>
</ul>
~~~

Each tool opens the generator for its own application, so the file picker shows the right file types and Excel gets its extra xlwings checkbox.
