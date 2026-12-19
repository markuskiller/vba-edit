# Known limitations

~~~{raw} html
<ul>
<li><strong>Windows and desktop Office only.</strong> vba-edit drives Office through its Windows automation interface. Office for Mac and Office on the web are not supported.</li>
<li><strong>Form layouts are designed in Office.</strong> The <code data-fixed="">.frx</code> of a UserForm is carried along but not editable as text, and Access forms and reports export only their code.</li>
<li><strong><code data-fixed="">edit</code> does not notice changes in the VBA editor.</strong> Use <code data-fixed="">export</code> to fetch them.</li>
<li><strong>Templates and add-ins</strong> (<code data-fixed="">.xltm</code>, <code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.potm</code>) are likely to work but little tested.</li>
<li><strong>Password-protected VBA projects</strong> must be unlocked in the VBA editor before Office allows access to their code.</li>
</ul>
~~~
