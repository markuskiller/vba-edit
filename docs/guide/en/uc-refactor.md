# Refactor offline, import selectively

~~~{raw} html
<p class="who">You have a long editing session ahead</p>
~~~

<!-- setup -->

A live session is not required. Export, close Office, work for as long as you like with search-and-replace across all modules, and push the result back when you are ready.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers
<span class="c"># ... edit, rename, reorganise; Office does not need to be running ...</span>
<span class="p">PS&gt; </span>excel-vba import -f Budget.xlsm --vba-directory src</pre>
~~~

~~~{raw} html
<p>If you only touched a few modules of a large project, import just those <span class="badge new">0.6</span>. It is faster, and nothing else in the document is rewritten:</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba import -f Budget.xlsm --vba-directory src --include "mod_10*.bas" helper.cls</pre>
~~~

~~~{raw} html
<p>Check the summary line at the end. Then open the VBA editor and choose <em>Debug › Compile</em>: a refactoring that looks fine as text can still fail to compile.</p>
~~~
