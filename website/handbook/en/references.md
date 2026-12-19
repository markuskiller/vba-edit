# references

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

A VBA project can reference external libraries, such as Microsoft Scripting Runtime, ActiveX Data Objects, or another document or add-in. The references live in the document, which makes them invisible in code review and easy to break when a file moves to another machine. This command makes them visible and portable.

~~~{raw} html
<div class="callout warn" data-only="access" hidden="">
<p class="callout-title">Not with Access in 0.5.1</p>
<p>With <code data-fixed="">access-vba</code>, every <code data-fixed="">references</code> subcommand and <code data-fixed="">--with-references</code> end with <em>Document object does not support VBA projects</em>. This is corrected in the development version.</p>
</div>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Subcommand</th><th>What it does</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">references list</code></td><td>Shows every reference with name, version, GUID, path and description.</td></tr>
<tr><td><code data-fixed="">references export</code></td><td>Writes the references to a TOML file.</td></tr>
<tr><td><code data-fixed="">references import -r FILE</code></td><td>Adds the references from a TOML file. Existing ones are skipped. With <code data-fixed="">--sync</code>, also removes references that are not in the file. A reference that cannot be added produces a warning; the exit code stays 0.</td></tr>
<tr><td><code data-fixed="">references validate</code></td><td>Reports broken references. Exits with code 1 if it finds any.</td></tr>
<tr><td><code data-fixed="">references add LIBRARY</code></td><td>Adds one reference by file path (<code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.dll</code>, <code data-fixed="">.olb</code>, …).</td></tr>
<tr><td><code data-fixed="">references remove NAME</code></td><td>Removes one reference by the name shown in <code data-fixed="">list</code>.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>All of them take <code data-fixed="">-f FILE</code> like the other commands. <code data-fixed="">export</code> and <code data-fixed="">import</code> take <code data-fixed="">-r FILE</code> (<code data-fixed="">--refs-file</code>) for the TOML file; the default is <code data-fixed="">&lt;document&gt;_refs.toml</code> next to the document.</p>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Save the document first</p>
<p>A <code data-fixed="">references</code> command with <code data-fixed="">-f</code> closes the document afterwards without saving, even if you had it open with unsaved changes. Save or close the document before you run one.</p>
</div>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references list -f Budget.xlsm
<span class="p">PS&gt; </span>excel-vba references list -f Budget.xlsm --no-default                       <span class="c"># only what you added</span>
<span class="p">PS&gt; </span>excel-vba references export -f Budget.xlsm -r budget-refs.toml --no-default
<span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm</pre>
~~~

## Three kinds of reference

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Kind</th><th>Meaning</th><th>Examples</th><th>Hide with</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">DEFAULT</code></td><td>Present in every new document.</td><td>VBA, the host application, stdole, Office</td><td><code data-fixed="">--no-default</code></td></tr>
<tr><td><code data-fixed="">INSTALLED</code></td><td>A library registered on the system, identified by its GUID.</td><td>Scripting Runtime, ADO</td><td><code data-fixed="">--no-installed</code></td></tr>
<tr><td><code data-fixed="">CUSTOM</code></td><td>A reference to a file, identified by its path.</td><td>your own <code data-fixed="">.dotm</code> or <code data-fixed="">.xlam</code></td><td><code data-fixed="">--no-custom</code></td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>The three filters work on <code data-fixed="">list</code> and <code data-fixed="">export</code> and can be combined.</p>
~~~

## The TOML file

~~~{raw} html
<p>The exported file is plain TOML that you can read, diff and edit. A <code data-fixed="">[metadata]</code> table records how it was produced, and each reference is one <code data-fixed="">[[references]]</code> entry:</p>
~~~

~~~{raw} html
<div class="codebox" data-label="shared-refs.toml">
<pre data-fixed=""><span class="c"># a registered library, found by GUID on any machine</span>
<span class="k">[[references]]</span>
name = <span class="s">"Scripting"</span>
guid = <span class="s">"{420B2830-E718-11CF-893D-00A0C9054228}"</span>
major = 1
minor = 0
description = <span class="s">"Microsoft Scripting Runtime"</span>

<span class="c"># a file reference, found by path</span>
<span class="k">[[references]]</span>
name = <span class="s">"SharedMacros"</span>
path = <span class="s">'\\server\share\templates\SharedMacros.dotm'</span>
major = 0
minor = 0</pre>
</div>
~~~

## Sync: make the document match the file

~~~{raw} html
<p>A plain <code data-fixed="">references import</code> only adds. With <code data-fixed="">--sync</code>, references that are not in the file are removed as well.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references import -r shared-refs.toml --sync</pre>
~~~

~~~{raw} html
<p>Two protections apply unless you add <code data-fixed="">--force-overwrite</code>: default references are never removed, and a file that was exported with filters is refused, because syncing from it would remove exactly the references you chose to leave out.</p>
~~~

(with-references)=
## References alongside the code

~~~{raw} html
<p><code data-fixed="">--with-references</code> is meant to handle the references in the same run as the code, in a file named <code data-fixed="">&lt;document&gt;_refs.toml</code> in the VBA folder. In 0.5.1 it only does so for <code data-fixed="">edit</code>:</p>
~~~

~~~{raw} html
<ul>
<li><code data-fixed="">edit --with-references</code> writes the file at the start and reads it again whenever you save it. References you added to the file are added to the document. The document is not saved at that moment; the references are stored with the next synced code change, or when you save the document yourself. Removing an entry from the file does not remove the reference; for that, use <code data-fixed="">references remove</code> or <code data-fixed="">references import --sync</code>.</li>
<li><code data-fixed="">export --with-references</code> and <code data-fixed="">import --with-references</code> transfer the code, then print <em>Could not export references</em> or <em>Could not import references</em> and leave the references alone. The exit code is 0.</li>
</ul>
~~~

~~~{raw} html
<p>With <code data-fixed="">export</code> and <code data-fixed="">import</code>, run the references commands as separate steps instead:</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba references export -f Budget.xlsm -r src/Budget_refs.toml
<span class="p">PS&gt; </span>excel-vba references import -f Budget.xlsm -r src/Budget_refs.toml</pre>
~~~
