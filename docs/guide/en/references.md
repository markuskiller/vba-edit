# references

<!-- setup -->

A VBA project can reference external libraries, such as Microsoft Scripting Runtime, ActiveX Data Objects, or another document or add-in. The references live in the document, which makes them invisible in code review and easy to break when a file moves to another machine. This command makes them visible and portable.

~~~{raw} html
<p data-only="access" hidden="">Access lists its database engine library (DAO) as <code data-fixed="">INSTALLED</code>. Review it before syncing references.</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Subcommand</th><th>What it does</th></tr></thead>
<tbody>
<tr><td><code data-fixed="">references list</code></td><td>Shows every reference with name, version, GUID, path and description.</td></tr>
<tr><td><code data-fixed="">references export</code></td><td>Writes the references to a TOML file.</td></tr>
<tr><td><code data-fixed="">references import -r FILE</code></td><td>Adds the references from a TOML file. Existing ones are skipped. With <code data-fixed="">--sync</code>, also removes references that are not in the file. Exits with code 1 if a reference could not be processed; the others are kept.</td></tr>
<tr><td><code data-fixed="">references validate</code></td><td>Reports broken references. Exits with code 1 if it finds any.</td></tr>
<tr><td><code data-fixed="">references add LIBRARY</code></td><td>Adds one reference by file path (<code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.dll</code>, <code data-fixed="">.olb</code>, …).</td></tr>
<tr><td><code data-fixed="">references remove NAME</code></td><td>Removes one reference by the name shown in <code data-fixed="">list</code>.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>All of them take <code data-fixed="">-f FILE</code> like the other commands. A document that is already open is used as it is and stays open. <code data-fixed="">export</code> and <code data-fixed="">import</code> take <code data-fixed="">-r FILE</code> (<code data-fixed="">--refs-file</code>) for the TOML file; the default is <code data-fixed="">&lt;document&gt;_refs.toml</code> next to the document.</p>
~~~

~~~{raw} html
<p>For an active cloud document you can list, validate, add and remove references directly. If vba-edit cannot locate the local copy, specify a local TOML path with <code data-fixed="">--refs-file</code> for reference export and import.</p>
~~~

~~~{raw} html
<div class="term" data-cast="references">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">references: list, filter, export, validate</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba references list -f Budget.xlsm
PS C:\Projects\budget&gt; excel-vba references list -f Budget.xlsm --no-default
PS C:\Projects\budget&gt; excel-vba references export -f Budget.xlsm -r budget-refs.toml --no-default
PS C:\Projects\budget&gt; excel-vba references validate -f Budget.xlsm</pre>
</div>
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
<p>By default, sync keeps default references and refuses filtered exports. Override these safeguards only with <code data-fixed="">--force-overwrite</code> or <code data-fixed="">force_overwrite = true</code> under <code data-fixed="">[references]</code>. The setting under <code data-fixed="">[general]</code> applies only to source exports.</p>
~~~

~~~{raw} html
<p>Sync rejects a file without a references list unless it is an empty export with vba-edit metadata. To request an empty list explicitly, put <code data-fixed="">references = []</code> at the top of the file before any table. This can remove all unprotected references.</p>
~~~

~~~{raw} html
<p>Plain import skips an existing GUID regardless of version. Sync validates the entire list before making changes. If a version differs, sync reports both versions, keeps the installed library, skips all removals and exits with code 1. With <code data-fixed="">--force-overwrite</code>, sync warns and continues with removals. A failed addition always blocks removals and returns 1. Successful additions are kept.</p>
~~~

(with-references)=
## References alongside the code

~~~{raw} html
<p><code data-fixed="">--with-references</code> on <code data-fixed="">export</code>, <code data-fixed="">import</code> and <code data-fixed="">edit</code> handles the references in the same run. The file is always named <code data-fixed="">&lt;document&gt;_refs.toml</code> and lives in the VBA folder.</p>
~~~

~~~{raw} html
<ul>
<li><code data-fixed="">export --with-references</code> writes it after the code.</li>
<li><code data-fixed="">import --with-references</code> restores the references first, then imports the code.</li>
<li><code data-fixed="">edit --with-references</code> writes it at the start and reads it again whenever you save it. References you added to the file are added to the document, and the document is saved. Removing an entry from the file does not remove the reference; for that, use <code data-fixed="">references remove</code> or <code data-fixed="">references import --sync</code>.</li>
</ul>
~~~

~~~{raw} html
<p>If the references cannot be written or restored, <code data-fixed="">export</code> and <code data-fixed="">import</code> still transfer the code, and end with a non-zero exit code.</p>
~~~

~~~{raw} html
<p>Reusing an older TOML file? Check <a href="versions.html#upgrade-refs">what can change during import and sync</a>.</p>
~~~
