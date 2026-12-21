# Let an AI assistant work on your macros

~~~{raw} html
<p class="who">You want help from a coding assistant</p>
~~~

<!-- setup -->

Assistants such as Copilot or Claude work on files. An Office document is a locked box to them; an exported folder is ordinary source code.

~~~{raw} html
<ol>
<li>Start an edit session in a terminal and leave it running.</li>
<li>Open the folder in your editor and let the assistant read and change the files there.</li>
<li>Each change it saves reaches Office within moments. Run the macro, look at the result, and tell the assistant what you saw.</li>
</ol>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --in-file-headers</pre>
~~~

A few lines of context save the assistant from the common mistakes. Put something like this in the instructions file your assistant reads:

~~~{raw} html
<div class="codebox" data-label="notes for the assistant">
<pre data-copy="">This folder holds VBA modules exported from Budget.xlsm with vba-edit.
- Files are encoded in Windows-1252 with CRLF line endings. Keep both.
- Do not edit the header at the top of a file (VERSION, BEGIN...END,
  Attribute lines) unless asked to.
- Never edit or create .frx files. Change UserForm code in the .frm only.
- Deleting a file deletes the module in the <span data-app-noun="">workbook</span>. Do not delete files
  to "clean up".
- An edit session is running: saving a file updates the <span data-app-noun="">workbook</span>.</pre>
</div>
~~~

~~~{raw} html
<p>For an agent that works without a live session, <code data-fixed="">import</code> is the better fit: it reports how many files were imported and exits with a non-zero code if one failed <span class="badge new">0.6</span>, which an agent can check before it claims success.</p>
~~~
