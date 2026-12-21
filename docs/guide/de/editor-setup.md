# Editor einrichten

~~~{raw} html
<p>Du kannst jeden Editor verwenden. Es lohnt sich, die <strong>Zeichenkodierung</strong> und die <strong>Syntaxhervorhebung</strong> einzurichten.</p>
~~~

Der VBA-Editor unterstützt Unicode nicht. Er speichert Code mit der Windows-Codepage deines Systems. In Westeuropa und den USA ist das üblicherweise Windows-1252. vba-edit schreibt Dateien standardmässig in derselben Kodierung. Stelle deinen Editor so ein, dass er sie auch in dieser Kodierung liest und speichert. Sonst können beim Rückimport in Office Umlaute, Akzente und Symbole wie € verloren gehen oder falsch erscheinen.

~~~{raw} html
<p>Füge in VS Code die folgenden Einträge in die Datei <code data-fixed="">settings.json</code> deiner Benutzereinstellungen ein. Falls du Profile verwendest, wiederhole das für jedes Profil. Eine VBA-Spracherweiterung stellt den Sprachmodus <code data-fixed="">vba</code> bereit.</p>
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
<p>Falls dein System eine andere Codepage verwendet oder du mit <a href="encoding.html"><code data-fixed="">--encoding</code></a> eine andere Kodierung vorgibst, stelle hier dieselbe Kodierung ein.</p>
~~~
