# Troubleshooting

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

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>What you see</th><th>What to do</th></tr></thead>
<tbody>
<tr><td><em>Cannot access VBA project</em>, or a "Trust access" message</td><td>Switch on <a href="trust.html">access to the VBA project</a>, then run <code>excel-vba check</code>.</td></tr>
<tr><td><em>No active … document found</em></td><td>Open the document first, or name it with <code data-fixed="">--file</code>.</td></tr>
<tr><td>Saved changes do not arrive in Office</td><td>Is the edit session still running, and did you save the file in the watched folder? With subfolders, start the session with <code data-fixed="">--rubberduck-folders</code>. If the document was closed, run <code data-fixed="">import</code> to apply what you saved in the meantime, then restart the session.</td></tr>
<tr><td><em>Found UserForm files … but preferred header option is not enabled</em></td><td>Add <code data-fixed="">--in-file-headers</code> or <code data-fixed="">--save-headers</code>. See <a href="headers.html">headers</a>.</td></tr>
<tr><td>A UserForm is empty after an import or a save</td><td>Its <code data-fixed="">.frm</code> had no header in the file. Go back to a copy of the document that still has the form, export with <code data-fixed="">--in-file-headers</code>, and work with those files. See <a href="import.html">import</a>.</td></tr>
<tr><td>A stray <code data-fixed="">Class1</code>, <code data-fixed="">Module1</code> or <code data-fixed="">UserForm1</code> appears</td><td>An import failed half-way, or an Access <code data-fixed="">Form_…</code> file was imported. Remove the stray module in the VBA editor and see <a href="import.html">import</a> and <a href="apps.html#apps-access">Access</a>.</td></tr>
<tr><td>Umlauts, accents or symbols turn into odd characters</td><td>Editor and vba-edit disagree about the encoding. Set your <a href="editor-setup.html">editor</a> to the code page vba-edit uses, and leave <code data-fixed="">--encoding</code> at its default.</td></tr>
<tr><td><em>File extension mismatch</em></td><td>The file belongs to another application. Use the tool named in the message.</td></tr>
<tr><td>Excel: <em>'NoneType' object has no attribute 'VBProject'</em></td><td>Another workbook with the same file name is open in Excel, which cannot open two of them. Close the other one.</td></tr>
<tr><td><em>Unexpected error: 'charmap' codec can't encode character</em> when the output is piped or redirected</td><td>The output contains a symbol such as ✓ that the redirected output cannot represent. The command itself has usually done its work. With the Python package, set <code data-fixed="">$env:PYTHONIOENCODING = "utf-8"</code> before running it.</td></tr>
<tr><td><em>Error loading configuration file</em></td><td>The file named with <code data-fixed="">--conf</code> is missing or not valid TOML. The command went on with default settings all the same: check what it did, correct the file and run it again. See <a href="config.html">config files</a> for how Windows paths are written.</td></tr>
<tr><td><em>Failed to export component …</em></td><td>That module was not written; the others were. With a non-default <code data-fixed="">--encoding</code>, a character outside ASCII is the usual reason: see <a href="encoding.html">encoding</a>.</td></tr>
<tr><td><code data-fixed="">access-vba references …</code> ends with an error</td><td>The references commands do not support Access in this version.</td></tr>
<tr><td>The <code data-fixed="">.exe</code> is blocked or flagged</td><td>The executables are unsigned. Verify the checksum as described in the <a href="https://github.com/markuskiller/vba-edit/blob/v0.5.1/SECURITY_VERIFICATION.md">verification guide</a>, or use the Python package.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>When something is unclear, run the command again with <code data-fixed="">--verbose --logfile</code> and read <code data-fixed="">vba_edit.log</code>. Attach it when you open an issue.</p>
~~~
