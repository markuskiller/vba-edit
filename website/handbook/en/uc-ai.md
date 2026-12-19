# Let an AI assistant work on your macros

~~~{raw} html
<p class="who">You want help from a coding assistant</p>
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
<p>An agent can also work without a live session and run <code data-fixed="">import</code> when it is done. The exit code does not tell it whether every file arrived, so have it read the output for <code data-fixed="">Failed to import</code> before it claims success.</p>
~~~
