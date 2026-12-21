# Known limitations

~~~{raw} html
<ul>
<li><strong>Windows and desktop Office only.</strong> vba-edit drives Office through its Windows automation interface. Office for Mac and Office on the web are not supported.</li>
<li><strong>OneDrive and SharePoint.</strong> Use the local path. After a session ends, the next command checks the web address against the OneDrive sync folders registered in Windows. If the mapping is missing or ambiguous, save and close the document, then use <code data-fixed="">--file</code> with the local path. For a synced VBA folder, select <strong>Always keep on this device</strong> in File Explorer and wait for the files to download.</li>
<li><strong>Form layouts are designed in Office.</strong> The <code data-fixed="">.frx</code> of a UserForm is carried along but not editable as text, and Access forms and reports export only their code.</li>
<li><strong>One-way <code data-fixed="">edit</code> does not notice changes in the VBA editor.</strong> Use <code data-fixed="">export</code>, or the experimental <a href="bidirectional.html">bidirectional mode</a>.</li>
<li><strong>Bidirectional editing covers standard and document modules only,</strong> and is experimental.</li>
<li><strong>A <code data-fixed="">.header</code> file edited alone is not synced.</strong> Save the matching code file too.</li>
<li><strong>Templates and add-ins</strong> (<code data-fixed="">.xltm</code>, <code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.potm</code>) are likely to work but little tested.</li>
<li><strong>Password-protected VBA projects</strong> must be unlocked in the VBA editor before Office allows access to their code.</li>
</ul>
~~~
