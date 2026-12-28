# Upgrading from 0.5.1 to 0.6.1

~~~{raw} html
<p>This documentation covers vba-edit<!-- edition -->. All four Office tools still accept the commands and options from 0.5.1. The same command can now select different files, change what gets saved or return a different exit code. If you already use 0.6.0, look for <strong>0.6.1</strong>. That label includes changes across the 0.6.1 pre-releases, so an early build may lack some fixes.</p>
~~~

~~~{raw} html
<p>From 0.6.1a2, the <a href="config-gen.html">Config Generator</a> uses standard Tkinter checkboxes in a dark theme. Existing TOML files work as before. A fresh install no longer pulls in Pillow or ttkbootstrap.</p>
~~~

~~~{raw} html
<p>From 0.6.1a3, the Windows build uses locked Python dependencies. CI checks that the distributions are at least seven days old and audits the installed packages for known vulnerabilities. If you use pip or uvx, your installer still selects compatible versions. No configuration changes are needed when upgrading from 0.6.1a2.</p>
~~~

(after-a4)=
## Before you run check

~~~{raw} html
<div class="callout warn">
<p><strong>Using 0.5.1 through 0.6.0a4?</strong> Save your work, close the Office application and run <code data-fixed="">check</code> in an empty folder. For <code data-fixed="">check all</code>, close all four applications. These versions can replace or delete <code data-fixed="">test.xlsm</code>, <code data-fixed="">test.docm</code>, <code data-fixed="">test.pptm</code> or <code data-fixed="">test.accdb</code> in the current folder and quit an application you had open.</p>
</div>
~~~

~~~{raw} html
<p>From 0.6.0rc1, <a href="check.html">check</a> uses a private temporary folder and leaves open applications running. If Access already has a database open, the check uses its VBA project.</p>
~~~

~~~{raw} html
<p><strong>For the first export after upgrading</strong>, back up the document and your source folder. Export to a fresh folder and compare it with your working copy before you import anything. Check the file locations, accented characters and UserForm layouts.</p>
~~~

(upgrade-config)=
## Installation and configuration

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th scope="col">Workflow and version</th><th scope="col">What changes for you</th></tr></thead>
<tbody>
<tr><td><strong>Python 3.10</strong><br/>0.6.0</td><td>Python 3.10 could run 0.5.1. For pip or uvx, use Python 3.11 or later. The <a href="install.html">Windows executables</a> need no separate Python installation.</td></tr>
<tr><td><strong>Relative paths</strong><br/>0.6.0</td><td>With <code data-fixed="">file = "Book.xlsm"</code> and a config in <code data-fixed="">conf</code>, <code data-fixed="">{file.path}/src</code> used to point to <code data-fixed="">conf/src</code> even when you opened the workbook from the current folder. It now points to <code data-fixed="">src</code> beside the workbook. Use <code data-fixed="">{config.path}/src</code> to keep the old location. <a href="config.html#placeholders">Path examples</a></td></tr>
<tr><td><strong>Excel with xlwings</strong><br/>0.6.1</td><td>A relative <code data-fixed="">-f</code> now starts in the folder where you run the command. Previously xlwings looked inside <code data-fixed="">--vba-directory</code>. Use an absolute workbook path if the two folders contain files with the same name.</td></tr>
<tr><td><strong>Unreadable configuration</strong><br/>0.6.0</td><td>A missing or malformed <code data-fixed="">--conf</code> file used to let the command continue with defaults, possibly on the active document. It now stops. Correct the file before retrying.</td></tr>
<tr><td><strong>Existing TOML files</strong><br/>0.6.1</td><td>Empty files, keys outside a table, unknown keys or tables and wrong value types now stop the command before it opens a document. Move settings from ignored tables such as <code data-fixed="">[excel]</code> to <code data-fixed="">[general]</code> or <code data-fixed="">[references]</code>. Use <code data-fixed="">false</code> without quotes. The <a href="config-gen.html">Config Generator</a> checks files on open and save.</td></tr>
<tr><td><strong>Shared settings</strong><br/>0.6.1</td><td>Settings under <code data-fixed="">[references]</code> can no longer redirect a source operation to another document. Put the source document under <code data-fixed="">[general]</code>. A <code data-fixed="">force_overwrite</code> setting there no longer authorises reference sync. Review <code data-fixed="">refs_file</code> too. <code data-fixed="">{file.name}_refs.toml</code> now expands instead of naming a literal file.</td></tr>
</tbody>
</table></div>
~~~

(upgrade-documents)=
## Open documents and cloud files

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th scope="col">Workflow and version</th><th scope="col">What changes for you</th></tr></thead>
<tbody>
<tr><td><strong>Who closes the document</strong><br/>0.6.0</td><td>In 0.5.1, <code data-fixed="">export</code> and <code data-fixed="">references -f</code> could close your open document and discard unsaved edits. Save first on old versions. Now close it yourself if a later step needs the file unlocked. PowerPoint now closes a presentation opened by <code data-fixed="">export</code> unless you pass <code data-fixed="">--keep-open</code>. <a href="document.html">Document handling</a></td></tr>
<tr><td><strong>OneDrive and SharePoint</strong><br/>0.6.1</td><td>Office may report a URL. The next command can reuse an open file when its local path can be verified. If verification fails, save and close it, then pass the synced local path with <code data-fixed="">--file</code>. For the VBA folder, select <strong>Always keep on this device</strong> in File Explorer. Active reference commands still work. For reference export or import, supply <code data-fixed="">-r</code> if the local path is unknown.</td></tr>
<tr><td><strong>Access databases</strong><br/>0.6.0</td><td>If Access reports several open databases, specify the intended database with <code data-fixed="">--file</code>. Import and edit now update existing form and report code. Check old <code data-fixed="">Form_*.cls</code> and <code data-fixed="">Report_*.cls</code> files before importing. They do not create missing forms or reports. <a href="apps.html#apps-access">Access</a></td></tr>
</tbody>
</table></div>
~~~

(upgrade-files)=
## Source files and folders

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th scope="col">Workflow and version</th><th scope="col">What changes for you</th></tr></thead>
<tbody>
<tr><td><strong>Class and form headers</strong><br/>0.6.0</td><td>A class imported for the first time could lose attributes stored in <code data-fixed="">Widget.header</code> beside <code data-fixed="">Widget.cls</code>. They now take effect on the first import. Check old headers for settings such as <code data-fixed="">VB_PredeclaredId</code>. A class with unchanged headers and no member attributes can now be updated in place. Changing its header or member attributes may still replace the class. <a href="headers.html">Header modes</a></td></tr>
<tr><td><strong>UserForms</strong><br/>0.6.1</td><td>An export or initial <code data-fixed="">edit</code> that would omit required form headers now stops <strong>before</strong> writing modules. Use <code data-fixed="">--in-file-headers</code> or <code data-fixed="">--save-headers</code> from the first export. Since 0.6.0, importing a <code data-fixed="">.frm</code> without a header fails and leaves the form intact. Re-export from an intact copy of the document.</td></tr>
<tr><td><strong>Rubberduck folders</strong><br/>0.6.0</td><td>Keep each <code data-fixed="">.frx</code> beside its <code data-fixed="">.frm</code> when copying or committing files. Import still looks in the root for older exports. A subfolder now determines the annotation for re-imported classes and forms too. Move sources out of dot-prefixed folders if you expect import or edit to see them.</td></tr>
<tr><td><strong>Starting <code data-fixed="">edit</code> in a folder tree</strong><br/>0.6.0</td><td>With <code data-fixed="">--rubberduck-folders</code>, <code data-fixed="">edit</code> used to export nested modules again on startup. It now keeps existing files when the header mode is unchanged and the required files are present. To refresh them from Office, run <code data-fixed="">export</code> explicitly after saving your local edits elsewhere.</td></tr>
<tr><td><strong>Folder and module names</strong><br/>0.6.1</td><td>An unsafe <code data-fixed="">@Folder</code> or invalid Windows component name now fails that module’s export. Use a relative annotation such as <code data-fixed="">'@Folder("Domain.Billing")</code>. Check the summary before using the other files. <a href="folders.html">Folder rules</a></td></tr>
<tr><td><strong>Text encoding</strong><br/>0.6.0</td><td><code data-fixed="">--encoding</code> now converts between the Windows code page and your files. With <code data-fixed="">--detect-encoding</code>, an export keeps each existing file’s encoding and uses the Windows code page for new files. Check accented characters. A class or form that needs a full import can fail if the code page cannot represent a character. <a href="encoding.html">Encoding</a></td></tr>
<tr><td><strong>Encoding overrides</strong><br/>0.6.1</td><td>An explicit <code data-fixed="">--encoding</code> now overrides <code data-fixed="">detect_encoding = true</code> in your config. Unknown encodings and transformations such as <code data-fixed="">unicode-escape</code> are rejected. A UTF-8 byte order mark is recognised even on other Windows code pages.</td></tr>
<tr><td><strong>Missing source folder</strong><br/>0.6.1</td><td><code data-fixed="">import</code> now fails if the VBA folder does not exist. Check the working directory and <code data-fixed="">--vba-directory</code> before running a scripted import.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<p>Plain <code data-fixed="">edit</code> still copies saved file changes into Office. Deleting a watched module file can delete its module. <a href="bidirectional.html">Bidirectional editing</a> remains opt-in.</p>
~~~

(upgrade-refs)=
## Reference files and sync

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th scope="col">Workflow and version</th><th scope="col">What changes for you</th></tr></thead>
<tbody>
<tr><td><strong><code data-fixed="">--with-references</code></strong><br/>0.6.0</td><td>Ordinary export and import could finish without transferring references. They now write or read <code data-fixed="">&lt;document&gt;_refs.toml</code> in the VBA folder, including in Access. Review an old file before import. Remove the flag for code alone. Saving the reference file during <code data-fixed="">edit</code> now saves additions in the document.</td></tr>
<tr><td><strong>Access references</strong><br/>0.6.0</td><td>The <code data-fixed="">references</code> commands now work in Access. Before syncing, check that the list includes the database engine library (DAO) if you need it. Access reports it as <code data-fixed="">INSTALLED</code>, so the default protection does not cover it.</td></tr>
<tr><td><strong>Handwritten lists</strong><br/>0.6.1</td><td><code data-fixed="">references import --sync</code> used to treat a missing list as empty. It now rejects missing or invalid lists before changes. Give each entry a name and either a path or a GUID with non-negative integers for <code data-fixed="">major</code> and <code data-fixed="">minor</code>. An empty export with vba-edit metadata still counts. Use top-level <code data-fixed="">references = []</code> only to request removal of all non-default references.</td></tr>
<tr><td><strong>Different library versions</strong><br/>0.6.1</td><td>For additions only, use <code data-fixed="">references import</code>. It skips a GUID already installed at any version. Sync now warns on a version mismatch, keeps the installed version, skips removals and returns 1. A failed addition also blocks removals. Successful additions can remain. A path-based reference can match its installed file even if the library name differs.</td></tr>
</tbody>
</table></div>
~~~

~~~{raw} html
<div class="callout warn">
<p><strong>Before forcing sync</strong>, compare the installed references with the <a href="references.html">TOML file</a>. <code data-fixed="">--force-overwrite</code> allows removals despite a version mismatch. It also allows filtered lists and permits removal of default references. It cannot override an invalid list or a failed addition.</p>
</div>
~~~

(upgrade-scripts)=
## Exit codes for scripts

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th scope="col">Workflow and version</th><th scope="col">What changes for you</th></tr></thead>
<tbody>
<tr><td><strong>Partial transfers</strong><br/>0.6.0</td><td>A failed module or reference could still give exit code 0. Failures now return 1 during <code data-fixed="">export</code>, the initial export of <code data-fixed="">edit</code>, <code data-fixed="">import</code> and <code data-fixed="">references import</code>, including transfers with <code data-fixed="">--with-references</code>. Successful changes can already be saved. Inspect the summary before retrying.</td></tr>
<tr><td><strong>Redirected output</strong><br/>0.6.0</td><td>A symbol that the output cannot represent used to stop a command even after it had completed its work. It now appears as a replacement character. Test the exit code instead of looking for a tick mark. The <code data-fixed="">no_color</code> config setting now takes effect too.</td></tr>
<tr><td><strong>VBA access checks</strong><br/>0.6.1</td><td><code data-fixed="">check</code> now returns 1 on failure. <code data-fixed="">check all</code> skips missing applications and fails if none are installed or any installed application fails. Check a specific application if your script requires it.</td></tr>
<tr><td><strong>Prompts and interruptions</strong><br/>0.6.1</td><td>At an export prompt, no input or a piped blank or “no” now returns 1. An interactive “no” still returns 0. Ctrl+C during <code data-fixed="">export</code> or <code data-fixed="">import</code> used to return 0. It now returns 130, as it does during <code data-fixed="">references</code> and <code data-fixed="">check</code>. Stopping a clean <code data-fixed="">edit</code> session still returns 0. See <a href="uc-auto.html#exit-codes">all exit codes</a>.</td></tr>
</tbody>
</table></div>
~~~

(upgrade-filter)=
## If you started using filters in 0.6.0

~~~{raw} html
<div class="callout warn">
<p><strong>Check saved exclusions before your first import or edit.</strong> With Rubberduck folders, <code data-fixed="">--exclude "Vendor*"</code> could skip <code data-fixed="">Vendor/Parser.bas</code> in 0.6.0. In 0.6.1 this pattern still excludes <code data-fixed="">VendorParser.bas</code>, but <code data-fixed="">Vendor/Parser.bas</code> is in scope again. Saving or deleting its file during a one-way edit can now change or delete that module in Office.</p>
</div>
~~~

~~~{raw} html
<p>To exclude both names starting with <code data-fixed="">Vendor</code> and the entire <code data-fixed="">Vendor</code> folder, use <code data-fixed="">--exclude "Vendor*" "Vendor/*"</code> or set both patterns in your TOML file.</p>
~~~

~~~{raw} html
<div class="codebox" data-label="vba-config.toml">
<pre data-copy=""><span class="k">[general]</span>
rubberduck_folders = true
exclude = [<span class="s">"Vendor*"</span>, <span class="s">"Vendor/*"</span>]</pre>
</div>
~~~

~~~{raw} html
<p>If you also have folders such as <code data-fixed="">VendorLegacy</code>, use <code data-fixed="">Vendor*/*</code> as the second pattern to cover all top-level folders starting with <code data-fixed="">Vendor</code>.</p>
~~~

~~~{raw} html
<p>In 0.6.0, <code data-fixed="">--include "Util*"</code> could select <code data-fixed="">Utils/Formatting.bas</code> during import and watching even when export skipped it. In 0.6.1 all three use the same <a href="filter.html">matching rules</a>. A pattern without a slash matches module and file names. Use <code data-fixed="">--include "Utils/*"</code> for the folder and its subfolders.</p>
~~~

~~~{raw} html
<p>See the <a href="https://github.com/markuskiller/vba-edit/blob/main/CHANGELOG.md">changelog</a> for the full release history.</p>
~~~

## Where features came from

~~~{raw} html
<div class="table-wrap"><table>
<thead><tr><th>Version</th><th>Introduced</th></tr></thead>
<tbody>
<tr><td>0.6.0</td><td>Bidirectional editing, module filter</td></tr>
<tr><td>0.5.1</td><td>Config Generator (<code data-fixed="">config-gen</code>)</td></tr>
<tr><td>0.5.0</td><td><code data-fixed="">references</code> commands, <code data-fixed="">--with-references</code>, <code data-fixed="">--skip-empty</code></td></tr>
<tr><td>0.4.4</td><td>Running through <code data-fixed="">uvx</code></td></tr>
<tr><td>0.4.1</td><td>Windows executables, coloured output, <code data-fixed="">--keep-open</code></td></tr>
<tr><td>0.4.0</td><td>PowerPoint, <code data-fixed="">--in-file-headers</code>, <code data-fixed="">--rubberduck-folders</code>, config files, safety prompts, <code data-fixed="">check all</code></td></tr>
<tr><td>0.3.0</td><td>Access, <code data-fixed="">check</code></td></tr>
</tbody>
</table></div>
~~~
