# Allow VBA access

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

Excel, Word and PowerPoint refuse programmatic access to VBA code until you switch it on, once per application:

~~~{raw} html
<p aria-label="Path in the Office menus" class="crumbs"><span>File</span><i>›</i><span>Options</span><i>›</i><span>Trust Center</span><i>›</i><span>Trust Center Settings…</span><i>›</i><span>Macro Settings</span><i>›</i><span>☑ Trust access to the VBA project object model</span></p>
~~~

Access has no such checkbox. It needs the database to be trusted instead: keep it in a trusted location or enable its content when Access asks.

~~~{raw} html
<p>Without this, commands stop with <em>Cannot access VBA project</em> and point you to the Trust Center. The <a href="check.html"><code data-fixed="">check</code></a> command tests the setting for you.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check</pre>
~~~
