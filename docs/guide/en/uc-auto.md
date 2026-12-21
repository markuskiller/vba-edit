# Scripts and automation

~~~{raw} html
<p class="who">You want this in a script</p>
~~~

<!-- setup -->

The commands are built to run unattended on a Windows machine that has Office installed.

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers --force-overwrite --no-color
<span class="p">PS&gt; </span>if ($LASTEXITCODE -ne 0) { throw "Export stopped (exit $LASTEXITCODE)" }
<span class="p">PS&gt; </span>git diff -- src
<span class="p">PS&gt; </span>excel-vba references validate -f Budget.xlsm
<span class="p">PS&gt; </span>if ($LASTEXITCODE -ne 0) { throw "Reference check stopped (exit $LASTEXITCODE)" }</pre>
~~~

~~~{raw} html
<ul>
<li><code data-fixed="">--force-overwrite</code> answers the prompts, <code data-fixed="">--no-color</code> keeps logs clean, <code data-fixed="">--logfile</code> keeps the details.</li>
<li>Hosted CI runners rarely have Office, so this is for your own build machine or a scheduled task. Office automation needs a logged-in desktop session.</li>
</ul>
~~~

(exit-codes)=
## Exit codes

~~~{raw} html
<p>Check <code data-fixed="">$LASTEXITCODE</code> immediately after each vba-edit command, before running Git or another program. A failed or interrupted transfer can leave some changes in place. Review the files before committing or retrying.</p>
~~~

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th scope="col">Code</th><th scope="col">What it means</th></tr></thead>
<tbody>
<tr><th scope="row">0</th><td>The command succeeded. Stopping a clean <code data-fixed="">edit</code> session with Ctrl+C or declining an interactive export also returns 0.</td></tr>
<tr><th scope="row">1</th><td>The operation failed, for example a partial import or broken references found by <code data-fixed="">references validate</code>. A <a href="bidirectional.html">bidirectional session</a> also returns 1 if changes are paused or pending, or a read error remains unresolved.</td></tr>
<tr><th scope="row">2</th><td>The command line could not be parsed. Check for an unknown option or a missing argument.</td></tr>
<tr><th scope="row">130</th><td>Ctrl+C interrupted <code data-fixed="">export</code>, <code data-fixed="">import</code>, <code data-fixed="">references</code> or <code data-fixed="">check</code>.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Updating a script? See <a href="versions.html#upgrade-scripts">which exit codes changed</a>.</p>
~~~
