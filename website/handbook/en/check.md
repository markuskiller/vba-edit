# check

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

Tests whether the application lets vba-edit reach VBA projects, and tells you what to change if not.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check          <span class="c"># this application</span>
<span class="p">PS&gt; </span>excel-vba check all      <span class="c"># Excel, Word, PowerPoint and Access</span></pre>
~~~

~~~{raw} html
<p>The check creates a scratch file named <code data-fixed="">test.xlsm</code>, <code data-fixed="">test.docm</code>, <code data-fixed="">test.pptm</code> or <code data-fixed="">test.accdb</code> in the current directory, tries to read its VBA project, and removes the file again. It starts the application if needed and closes it at the end.</p>
~~~

~~~{raw} html
<div class="callout warn">
<p class="callout-title">Run it from an empty folder, with the application closed</p>
<p>A file of that name that is already in the current directory is overwritten or deleted. The application is closed at the end even if you had it open. So run <code data-fixed="">check</code> from an empty folder, after you have saved and closed your documents.</p>
</div>
~~~
