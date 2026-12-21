# Put it under version control

~~~{raw} html
<p class="who">You maintain a <span data-app-noun="">workbook</span> that matters</p>
~~~

<!-- setup -->

~~~{raw} html
<p>Until now, "what changed since last month?" had no answer. After this, it is one <code data-fixed="">git diff</code>.</p>
~~~

~~~{raw} html
<ol>
<li>Export the code with complete headers, so the files are full modules, and commit the result as your baseline.</li>
<li>Work with <code data-fixed="">edit</code> running. Commit when a change is done.</li>
<li>If you also changed code in the VBA editor, run <code data-fixed="">export</code> before committing so the files have it.</li>
</ol>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba export -f Budget.xlsm --vba-directory src --in-file-headers
<span class="p">PS&gt; </span>git init -b main
<span class="p">PS&gt; </span>git add src
<span class="p">PS&gt; </span>git commit -m "Baseline export of Budget.xlsm"</pre>
~~~

~~~{raw} html
<div class="term" data-cast="git">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">baseline, a day's work, and its diff</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; git status --short
PS C:\Projects\budget&gt; git diff src/Helpers.bas</pre>
</div>
~~~

~~~{raw} html
<p>A sensible <code data-fixed="">.gitignore</code> for such a repository:</p>
~~~

~~~{raw} html
<div class="codebox" data-label=".gitignore">
<pre data-copy="" data-fixed="">.vba-edit/        <span class="c"># state of bidirectional sessions</span>
vba_edit.log*     <span class="c"># log files</span>
~$*               <span class="c"># Office lock files</span></pre>
</div>
~~~

~~~{raw} html
<p>Do commit the <code data-fixed="">.frx</code> files of UserForms: they are binary, but the forms cannot be rebuilt without them. Whether to commit the Office file itself is your call. It is the one thing that contains everything (sheets, data, forms), but it is binary and changes on every save.</p>
~~~

Tell Git not to convert line endings in VBA files, since the VBA editor expects Windows line endings:

~~~{raw} html
<div class="codebox" data-label=".gitattributes">
<pre data-copy="" data-fixed="">*.bas  text eol=crlf working-tree-encoding=CP1252
*.cls  text eol=crlf working-tree-encoding=CP1252
*.frm  text eol=crlf working-tree-encoding=CP1252
*.frx  binary</pre>
</div>
~~~

~~~{raw} html
<p class="muted">The <code data-fixed="">working-tree-encoding</code> part is optional. It makes Git store the files as UTF-8 internally, so that diffs on hosting sites show special characters correctly.</p>
~~~
