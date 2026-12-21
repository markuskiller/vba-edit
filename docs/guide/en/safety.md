# Safety prompts

<!-- setup -->

vba-edit asks before it does something you might regret, and refuses a few things outright.

~~~{raw} html
<div class="term" data-cast="safety">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">export over existing files: declined, then accepted with a new header mode</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba export -f Budget.xlsm --vba-directory src --save-headers
PS C:\Projects\budget&gt; excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers</pre>
</div>
~~~

~~~{raw} html
<dl class="opts">
<div><dt>Existing files</dt><dd><code data-fixed="">export</code> counts the VBA files already in the folder and asks before overwriting them. The default answer is No.</dd></div>
<div><dt>Header mode change</dt><dd>When the header option differs from the previous export, vba-edit tells you, re-exports the modules and cleans up <code data-fixed="">.header</code> files that are no longer needed.</dd></div>
<div><dt>UserForms without headers</dt><dd>If a UserForm needs a header option, export and one-way edit stop before writing modules. See <a href="headers.html">headers</a>.</dd></div>
<div><dt>Failed updates</dt><dd>If replacing a module's code fails half-way, the previous code is restored rather than leaving the module empty. A class module or UserForm that is replaced as a whole is copied first and put back if the new version cannot be imported.</dd></div>
</dl>
~~~

## --force-overwrite

~~~{raw} html
<p>For scripts, <code data-fixed="">--force-overwrite</code> answers the prompts for you and proceeds. It does not switch off the UserForm check.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --force-overwrite</pre>
~~~

If the command cannot read an answer, it exports nothing and exits with code 1. In one-way edit mode, skipping prompts still leaves existing source files in place when the header mode is unchanged.
