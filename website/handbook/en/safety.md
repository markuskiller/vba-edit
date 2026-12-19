# Safety prompts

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

vba-edit asks before it does something you might regret, and refuses a few things outright.

~~~{raw} html
<dl class="opts">
<div><dt>Existing files</dt><dd><code data-fixed="">export</code> counts the VBA files already in the folder and asks before overwriting them. The default answer is No.</dd></div>
<div><dt>Header mode change</dt><dd>When the header option differs from the previous export, vba-edit tells you, re-exports the modules and cleans up <code data-fixed="">.header</code> files that are no longer needed.</dd></div>
<div><dt>UserForms without headers</dt><dd>Not exported without a header option. On import there is no such check: see the warning under <a href="import.html">import</a>.</dd></div>
</dl>
~~~

## --force-overwrite

~~~{raw} html
<p>For scripts, <code data-fixed="">--force-overwrite</code> answers the prompts for you and proceeds. It does not switch off the UserForm check.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --force-overwrite</pre>
~~~

Without it, a run that cannot ask (because nobody is at the keyboard) treats the question as answered with No and exports nothing.
