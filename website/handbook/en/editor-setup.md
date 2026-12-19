# Editor setup

~~~{raw} html
<p>Any editor works. Two things are worth setting up: the file <strong>encoding</strong> and <strong>syntax highlighting</strong>.</p>
~~~

The VBA editor is not Unicode-aware; it stores code in the Windows code page of your system, which is Windows-1252 on Western European and US systems. vba-edit writes files in that same encoding by default, so your editor should read and save them the same way. Otherwise umlauts, accents and symbols such as € get mangled on the way back.

~~~{raw} html
<p>For VS Code, add this to your user <code data-fixed="">settings.json</code> (and to each profile, if you use profiles). A VBA language extension provides the <code data-fixed="">vba</code> language mode.</p>
~~~

~~~{raw} html
<div class="codebox" data-label="settings.json">
<pre data-copy="" data-fixed="">"[vba]": {
    "files.encoding": "windows1252"
},
"files.associations": {
    "*.bas": "vba",
    "*.cls": "vba",
    "*.frm": "vba"
}</pre>
</div>
~~~

~~~{raw} html
<p>If your system uses another code page, or you pass a different <a href="encoding.html"><code data-fixed="">--encoding</code></a>, set the same one here.</p>
~~~
