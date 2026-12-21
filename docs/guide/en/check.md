# check

<!-- setup -->

~~~{raw} html
<p>Tests whether vba-edit can access VBA projects. A successful check returns 0. A failed check returns 1. <code data-fixed="">check all</code> skips missing applications and returns 1 if none are installed or any installed application fails.</p>
~~~

~~~{raw} html
<p>Using 0.5.1 through 0.6.0a4? <a href="versions.html#after-a4">Read the precautions before running either check</a>.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba check          <span class="c"># this application</span>
<span class="p">PS&gt; </span>excel-vba check all      <span class="c"># Excel, Word, PowerPoint and Access</span></pre>
~~~

The check creates a scratch file in a temporary folder of its own, tries to read its VBA project, then closes the scratch file and removes the folder. It starts the application if needed and closes it again; an application you already had open stays open, with your documents untouched. If Access already has a database open, the check looks at that database's project and creates nothing.
