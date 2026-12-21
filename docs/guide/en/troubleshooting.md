# Troubleshooting

<!-- setup -->

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>What you see</th><th>What to do</th></tr></thead>
<tbody>
<tr><td><em>Cannot access VBA project</em>, or a "Trust access" message</td><td>Switch on <a href="trust.html">access to the VBA project</a>, then run <code>excel-vba check</code>.</td></tr>
<tr><td><em>No active … document found</em></td><td>Open the document first, or name it with <code data-fixed="">--file</code>.</td></tr>
<tr><td>Saved changes do not arrive in Office</td><td>Is the edit session still running, and did you save the file in the watched folder? With subfolders, start the session with <code data-fixed="">--rubberduck-folders</code>. If the document was closed, run <code data-fixed="">import</code> to apply what you saved in the meantime, then restart the session.</td></tr>
<tr><td><em>UserForms require their full header information.</em></td><td>Add <code data-fixed="">--in-file-headers</code> or <code data-fixed="">--save-headers</code>. See <a href="headers.html">headers</a>.</td></tr>
<tr><td>A <code data-fixed="">.frm</code> is refused on import for having no header</td><td>Export the form again with a header option. The form in the document was not changed.</td></tr>
<tr><td>Umlauts, accents or symbols turn into odd characters</td><td>Editor and vba-edit disagree about the encoding. Set your <a href="editor-setup.html">editor</a> to the code page vba-edit uses, or pass a matching <code data-fixed="">--encoding</code>.</td></tr>
<tr><td><em>File extension mismatch</em></td><td>The file belongs to another application. Use the tool named in the message.</td></tr>
<tr><td>Excel: <em>… cannot open a second one with the same name</em></td><td>Another workbook with the same file name is open in Excel, which cannot open two of them. Close the other one.</td></tr>
<tr><td><em>Error loading configuration file</em></td><td>Check the path and TOML syntax. Supply at least one option under <code data-fixed="">[general]</code> or <code data-fixed="">[references]</code>. Check table names, keys and value types against <a href="config.html">the configuration tables</a>.</td></tr>
<tr><td><em>Office reports a URL for an open document</em></td><td>The local copy could not be verified. Save and close the document, then rerun the command with <code data-fixed="">--file</code> and the local path.</td></tr>
<tr><td><em>Office reports a cloud URL for the active document</em></td><td>For reference export or import give a local TOML path with <code data-fixed="">--refs-file</code>. For source files or placeholders, save and close the document and specify its local path with <code data-fixed="">--file</code>.</td></tr>
<tr><td><em>… VBA components could not be exported</em></td><td>The modules named in the message failed; the others were written. The lines above the message give the reason for each. See <a href="export.html#export-result">result and exit code</a>.</td></tr>
<tr><td><em>… contains a character the VBA editor cannot store in its code page</em></td><td>The module has a character outside the Windows code page, which Office cannot hold. Replace it, for example with <code data-fixed="">ChrW()</code> in a string. See <a href="encoding.html">encoding</a>.</td></tr>
<tr><td>Bidirectional: <em>PAUSED …</em></td><td>Both sides changed, or something was deleted, renamed or moved. Compare the saved versions, then see <a href="bidirectional.html#paused">clearing a pause</a>: only a disagreement about the code is settled by <code data-fixed="">--sync-resolve</code> alone.</td></tr>
<tr><td>Bidirectional: <em>Cannot reuse … state.json</em></td><td>The session was started with other encoding, header or folder options than before. Restart with the original ones, or <a href="bidirectional.html#reset-state">reset the session state</a> to carry on with the new ones.</td></tr>
<tr><td>The <code data-fixed="">.exe</code> is blocked or flagged</td><td>The executables are unsigned. Verify the checksum as described in the <a href="https://github.com/markuskiller/vba-edit/blob/main/SECURITY_VERIFICATION.md">verification guide</a>, or use the Python package.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>When something is unclear, run the command again with <code data-fixed="">--verbose --logfile</code> and read <code data-fixed="">vba_edit.log</code>. Attach it when you open an issue.</p>
~~~
