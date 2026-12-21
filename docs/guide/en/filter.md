# Module filter

~~~{raw} html
<div class="vba-marks"><span class="badge new">0.6</span></div>
~~~

<!-- setup -->

~~~{raw} html
<p><code data-fixed="">--include</code> and <code data-fixed="">--exclude</code> decide which modules a command touches. They work on <code data-fixed="">edit</code>, <code data-fixed="">export</code> and <code data-fixed="">import</code>.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import --include "mod_10*.bas" helper.cls        <span class="c"># only what you changed</span>
<span class="p">PS&gt; </span>excel-vba edit --exclude "Vendor_*" LockedForm.frm         <span class="c"># leave these alone</span>
<span class="p">PS&gt; </span>excel-vba export --rubberduck-folders --include "Utils/*"  <span class="c"># one folder</span></pre>
~~~

~~~{raw} html
<p>A pattern without a slash matches module names (<code data-fixed="">Module1</code>) and filenames (<code data-fixed="">Helpers_*.cls</code>). A pattern with a slash (<code data-fixed="">Utils/*</code>) matches paths relative to the VBA folder. Both accept shell wildcards (<code data-fixed="">*</code>, <code data-fixed="">?</code>) and ignore case. If you use Rubberduck folders, <a href="versions.html#upgrade-filter">review saved exclusions from 0.6.0</a>.</p>
~~~

~~~{raw} html
<ul>
<li><code data-fixed="">--include</code> keeps only matching modules. <code data-fixed="">--exclude</code> drops matching modules and is applied afterwards, so it wins.</li>
<li>Both take several patterns and can be repeated. Quote patterns that contain <code data-fixed="">*</code> so the shell passes them through.</li>
<li>In an <code data-fixed="">edit</code> session the filter applies to the first export and to every later file event, deletions included. An excluded module is never touched, and neither are its files.</li>
<li>A UserForm's <code data-fixed="">.frx</code> follows whatever was decided for its <code data-fixed="">.frm</code>.</li>
</ul>
~~~

~~~{raw} html
<div class="term" data-cast="filter">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">import two modules, export without the document modules</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba import -f Budget.xlsm --vba-directory src --include "Rep*" Helpers.bas
PS C:\Projects\budget&gt; excel-vba export -f Budget.xlsm --vba-directory modules-only --exclude "Sheet*" ThisWorkbook</pre>
</div>
~~~

~~~{raw} html
<p>In a <a href="config.html">config file</a> the same filter is written as lists. Patterns given on the command line replace the lists from the config file; they are not added to them.</p>
~~~

~~~{raw} html
<pre data-fixed="">include = [<span class="s">"Module1"</span>, <span class="s">"Helpers_*.cls"</span>, <span class="s">"Utils/*"</span>]
exclude = [<span class="s">"Vendor_*"</span>, <span class="s">"LockedForm.frm"</span>]</pre>
~~~
