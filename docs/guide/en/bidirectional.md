# Bidirectional editing

~~~{raw} html
<div class="vba-marks"><span class="badge exp">experimental</span> <span class="badge new">0.6</span></div>
~~~

<!-- setup -->

~~~{raw} html
<p>A plain <code data-fixed="">edit</code> session moves code one way, from files to Office. With <code data-fixed="">--bidirectional</code>, code you change in the VBA editor is written back to your files too. You can fix a line in the debugger, switch to your editor, and find it there.</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --bidirectional --in-file-headers</pre>
~~~

~~~{raw} html
<div class="callout exp">
<p class="callout-title">Experimental</p>
<p>This mode is new and deliberately cautious: when it is not sure which side is right, it stops and asks instead of guessing. It has been exercised with real Excel, Word, PowerPoint and Access, but it has far fewer hours behind it than the one-way mode. Use it on projects that are in version control.</p>
</div>
~~~

## How it decides

For each module, vba-edit remembers the last state in which the file and Office agreed. That remembered state is the baseline. A change is copied only when the other side still equals the baseline:

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>File vs. baseline</th><th>Office vs. baseline</th><th>Result</th></tr></thead>
<tbody>
<tr><td>changed</td><td>same</td><td class="yes">File is imported into Office</td></tr>
<tr><td>same</td><td>changed</td><td class="yes">Office code is exported to the file</td></tr>
<tr><td>changed</td><td>changed, to the same text</td><td class="yes">Nothing to do; new baseline</td></tr>
<tr><td>changed</td><td>changed, differently</td><td class="part">Paused as a conflict</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p><strong>Timing.</strong> A saved file reaches Office once it has been stable for two scans, about five seconds. Code edited in the VBA editor is written to the file as soon as the Office application loses focus, which is exactly the moment you switch to your editor; without that trigger it follows after the same five seconds of quiet.</p>
~~~

~~~{raw} html
<div class="term" data-cast="bidirectional">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">both directions, then a conflict and its resolution</span></div>
<pre class="term-body tall" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src --bidirectional --in-file-headers
PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src --bidirectional --in-file-headers --sync-resolve files --sync-component Reporting</pre>
<p class="term-foot">In this recording the VBA-editor edits were made by a script through Office automation, and the focus change did not happen, so the first export arrived after the settling time.</p>
</div>
~~~

## What is synchronised

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Component</th><th>Two-way?</th></tr></thead>
<tbody>
<tr><td>Standard modules</td><td class="yes">Yes, in all four applications</td></tr>
<tr><td>Excel workbook and worksheet code, Word <code data-fixed="">ThisDocument</code></td><td class="yes">Yes</td></tr>
<tr><td>New standard module, created on either side</td><td class="yes">Yes (in Access, save a new module in Access first)</td></tr>
<tr><td>Class modules, UserForms</td><td class="no">No, reported as excluded at start</td></tr>
<tr><td>Access form and report code</td><td class="no">No</td></tr>
<tr><td>References, and changes that affect only hidden attributes</td><td class="no">No</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Excluded components are simply not part of the session. To change them, stop and use <code data-fixed="">import</code> or a one-way <code data-fixed="">edit</code>.</p>
~~~

~~~{raw} html
<p>Module names can include non-ASCII letters, for example <code data-fixed="">Grüsse</code>. Which names Office accepts depends on the Windows code page. If a name is unsafe as a filename, the session warns and skips that module.</p>
~~~

## When it pauses

A paused module is left alone on both sides until you decide. Other modules keep syncing. A module is paused when:

~~~{raw} html
<ul>
<li>both sides changed differently since the baseline;</li>
<li>a file was deleted, renamed or moved, or a module disappeared in Office. Nothing is ever deleted for you in this mode;</li>
<li>the header or the module type changed;</li>
<li>an import would strip procedure or member attributes;</li>
<li>at start, the file and Office differ from what the last session left, for example after reopening a document that was closed without saving.</li>
</ul>
~~~

~~~{raw} html
<p>For each pause, both versions and the baseline are saved under <code data-fixed="">&lt;vba-directory&gt;\.vba-edit\conflicts\</code>, and the message tells you where. Compare them with your diff tool. What clears the pause depends on why it happened.</p>
~~~

(paused)=
## Clearing a pause

~~~{raw} html
<p>A disagreement about the <em>code</em> of a module is settled by restarting the session and naming the side that is right:</p>
~~~

~~~{raw} html
<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src --bidirectional --in-file-headers --sync-resolve office --sync-component Module1</pre>
~~~

~~~{raw} html
<p><code data-fixed="">--sync-resolve office</code> keeps the code that is in Office and writes it to the file. <code data-fixed="">--sync-resolve files</code> keeps your file and imports it. Either applies to the one component named with <code data-fixed="">--sync-component</code>; resolve several by restarting once for each. <code data-fixed="">--force-overwrite</code> does not resolve conflicts.</p>
~~~

These two options alone do not settle a pause that is about where a module is, what it is called, or whether it exists. Those need a step of your own first:

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Why it paused</th><th>What clears it</th></tr></thead>
<tbody>
<tr><td>Both sides changed the code, or file and Office differ at start</td><td>Restart with <code data-fixed="">--sync-resolve office</code> or <code data-fixed="">--sync-resolve files</code>.</td></tr>
<tr><td>A file was deleted; the module is still in Office</td><td>To get the file back, restart with <code data-fixed="">--sync-resolve office</code>.</td></tr>
<tr><td>A standard module was removed in Office; the file is still there</td><td>To get the module back, restart with <code data-fixed="">--sync-resolve files</code>.</td></tr>
<tr><td>You want the module gone for good</td><td>Remove it on both sides, the module in the VBA editor and its file, then <a href="bidirectional.html#reset-state">reset the session state</a>.</td></tr>
<tr><td>A file was renamed</td><td>Rename it back, then <a href="bidirectional.html#reset-state">reset the session state</a>. To rename a module, rename it in the VBA editor instead: it arrives as a new file. Delete the old file, then reset the session state.</td></tr>
<tr><td>A file was moved to another folder (<code data-fixed="">--rubberduck-folders</code>)</td><td>To undo: move the file back and restart with <code data-fixed="">--sync-resolve office</code>. To make the move real: set the module's <code data-fixed="">'@Folder</code> annotation in the VBA editor to the new folder, then restart with <code data-fixed="">--sync-resolve office</code>.</td></tr>
<tr><td>The <code data-fixed="">'@Folder</code> annotation was changed in the VBA editor</td><td>Delete the file in the old folder, then restart with <code data-fixed="">--sync-resolve office</code>: the file is written to the new folder.</td></tr>
<tr><td>The header in the file was changed</td><td>Headers are not imported in this mode. <code data-fixed="">--sync-resolve office</code> brings the file back in line with Office.</td></tr>
<tr><td>The file changed, and the module has procedure or member attributes</td><td><code data-fixed="">--sync-resolve files</code> is refused, because the import would strip the attributes. Make the change in the VBA editor, then restart with <code data-fixed="">--sync-resolve office</code>. That overwrites the file; your edited version stays in the conflict folder.</td></tr>
</tbody>
</table></div>
~~~

(reset-state)=
## Resetting the session state

~~~{raw} html
<p>When a module no longer exists on either side there is nothing left to resolve, but the session still remembers it and keeps reporting the pause. To start from a clean slate, stop the session, delete <code data-fixed="">&lt;vba-directory&gt;\.vba-edit\state.json</code>, and start again without <code data-fixed="">--sync-resolve</code>. Every module whose file and Office code are identical becomes the new baseline. A module that differs, or exists on one side only, is paused as a difference at start, and <code data-fixed="">--sync-resolve</code> settles it as described above.</p>
~~~

## Rules of the road

~~~{raw} html
<ul>
<li><strong>Keep the settings stable.</strong> Restart with the same encoding, header and folder options. The session state records them and refuses to continue with different ones.</li>
<li><strong>Keep <code data-fixed="">.vba-edit\</code>.</strong> It holds the baselines and recovery snapshots. Add it to <code data-fixed="">.gitignore</code>, and do not delete it between sessions.</li>
<li><strong>Imports save the document.</strong> In Excel, Word and PowerPoint, every import saves the whole document, including unrelated changes you made to it. In Access, the changed module is saved.</li>
<li><strong>Exports can contain unsaved code.</strong> What you see in the VBA editor is what gets written, whether or not the document has been saved.</li>
<li><strong>Unsaved editor buffers are invisible.</strong> vba-edit sees files, not what is typed in your editor. Work on a module on one side at a time.</li>
<li><strong>Nothing happens in run or break mode.</strong> While a macro is running or stopped in the debugger, synchronisation waits.</li>
<li><strong>Stopping.</strong> <kbd>Ctrl</kbd>+<kbd>C</kbd> leaves Office open. If modules are still paused or pending, the command ends with a non-zero exit code.</li>
</ul>
~~~

~~~{raw} html
<p>The mode cannot be combined with <code data-fixed="">--xlwings</code>, <code data-fixed="">--with-references</code> or <code data-fixed="">--detect-encoding</code>. In a config file it is <code data-fixed="">bidirectional = true</code>.</p>
~~~

~~~{raw} html
<p class="muted">Performance note for large projects: between syncs, code that Excel, Word or PowerPoint report as unchanged since the last save is not read again, so the background scans stay light.</p>
~~~
