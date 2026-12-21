# Allow VBA access

Excel, Word and PowerPoint refuse programmatic access to VBA code until you switch it on, once per application:

~~~{raw} html
<p aria-label="Path in the Office menus" class="crumbs"><span>File</span><i>›</i><span>Options</span><i>›</i><span>Trust Center</span><i>›</i><span>Trust Center Settings…</span><i>›</i><span>Macro Settings</span><i>›</i><span>☑ Trust access to the VBA project object model</span></p>
~~~

Access has no such checkbox. It needs the database to be trusted instead: keep it in a trusted location or enable its content when Access asks.

~~~{raw} html
<p>Without this, commands stop with <em>Cannot access VBA project</em> and point you to the Trust Center. The <a href="check.html"><code data-fixed="">check</code></a> command tests the setting for you.</p>
~~~

~~~{raw} html
<div class="term" data-cast="check">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">check</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba check</pre>
</div>
~~~
