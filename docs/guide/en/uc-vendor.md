# Edit your code, not the vendor's

~~~{raw} html
<div class="vba-marks"><span class="badge new">0.6</span></div>
~~~

~~~{raw} html
<p class="who">Your project contains code that is not yours</p>
~~~

Many workbooks carry third-party modules, generated code, or a form nobody dares to touch. Exclude them once and no command will export, overwrite or delete them.

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
file = <span class="s">"Budget.xlsm"</span>
vba_directory = <span class="s">"src"</span>
in_file_headers = true
exclude = [<span class="s">"Vendor_*"</span>, <span class="s">"JsonConverter"</span>, <span class="s">"LockedForm.frm"</span>]</pre>
</div>
~~~

~~~{raw} html
<p>Using Rubberduck folders? <a href="versions.html#upgrade-filter">Exclude the vendor folder explicitly</a> to cover modules with any name.</p>
~~~

~~~{raw} html
<p>The reverse works too. To look after a handful of modules in a large project, list them with <code data-fixed="">include</code> and everything else is left out.</p>
~~~
