# config-gen

<!-- setup -->

~~~{raw} html
<p>Use the Config Generator to create or edit a <a href="config.html">config file</a> without writing TOML by hand. Each Office tool opens a file picker for its own document types. Only Excel offers the <a href="apps.html#apps-excel">xlwings option</a>.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba config-gen</pre>
~~~

The generator is included with vba-edit. If Python cannot find Tkinter, modify your Python installation and enable **Tcl/Tk and IDLE**. The Windows executables include Tk.

(config-general)=
## General

~~~{raw} html
<p>Choose the document, VBA directory, <a href="headers.html">header mode</a> and encoding. To start from an existing file, select <strong>Open Config…</strong>. The <strong>TOML Preview</strong> updates as you change settings. Drag the divider up to see more lines.</p>
<p>Separate <a href="filter.html">module patterns</a> with spaces or commas. Put double quotes around a pattern that contains either. In the example, <code data-fixed="">Vendor_*</code> matches names and <code data-fixed="">"Third Party/*"</code> matches files under the <code data-fixed="">Third Party</code> folder.</p>
~~~

~~~{raw} html
<figure>
<div class="shot"><button aria-label="Enlarge General tab" type="button"><img alt="Excel Config Generator with embedded headers, metadata, Rubberduck folders and two exclusion patterns selected" height="1349" loading="lazy" src="_static/img/config-gen.png" width="1200"/></button></div>
<figcaption>In this Excel project, <code data-fixed="">{file.path}\src</code> puts the source folder beside <code data-fixed="">Budget.xlsm</code>.</figcaption>
</figure>
~~~

(config-references)=
## References

~~~{raw} html
<p>Choose a separate file for <a href="references.html">reference export and import</a>. The three filters apply to <code data-fixed="">references list</code> and <code data-fixed="">references export</code>. The <strong>Include VBA references alongside code</strong> checkbox on <strong>General</strong> works independently. It uses <code data-fixed="">&lt;document&gt;_refs.toml</code> in the VBA directory.</p>
<figure>
<div class="shot"><button aria-label="Enlarge References tab" type="button"><img alt="References tab with built-in references excluded and the TOML preview showing both general and reference settings" height="920" loading="lazy" src="_static/img/config-gen-references.png" width="1200"/></button></div>
<figcaption>Here, <code data-fixed="">references export</code> writes <code data-fixed="">budget-refs.toml</code> beside the workbook and leaves out the built-in references.</figcaption>
</figure>
~~~

(config-save)=
## Save and reuse the settings

~~~{raw} html
<p>Choose <strong>Save Config…</strong> and save the configuration as <code data-fixed="">vba-config.toml</code> in your project folder. Run these commands from that folder to start an editing session or export the references.</p>
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit --conf vba-config.toml</pre>
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references export --conf vba-config.toml</pre>
<p>The generator checks the configuration on open and save using the <a href="config.html">command-line rules</a>. It keeps valid settings without a matching control, but rewrites the file, including its formatting and comments. The window title and the generated TOML comment show your installed version.</p>
~~~
