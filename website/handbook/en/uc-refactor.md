# Refactor offline, import afterwards

~~~{raw} html
<p class="who">You have a long editing session ahead</p>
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

A live session is not required. Export, close Office, work for as long as you like with search-and-replace across all modules, and push the result back when you are ready.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers
<span class="c"># ... edit, rename, reorganise; Office does not need to be running ...</span>
<span class="p">PS&gt; </span>excel-vba import -f Budget.xlsm --vba-directory src</pre>
~~~

~~~{raw} html
<p>Read the output for files that failed. Then open the VBA editor and choose <em>Debug › Compile</em>: a refactoring that looks fine as text can still fail to compile.</p>
~~~
