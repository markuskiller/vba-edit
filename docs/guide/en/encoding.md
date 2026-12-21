# Encoding

~~~{raw} html
<p>Two encodings are involved. The VBA editor is not Unicode-aware: it reads and writes code in the Windows code page of the system, which is <code data-fixed="">cp1252</code> on Western European and US systems. Your files are in that same code page by default, or in an encoding you choose, and vba-edit converts between the two.</p>
~~~

~~~{raw} html
<dl class="opts">
<div><dt>--encoding ENC <small>-e</small></dt><dd>The encoding of the files in the VBA folder, for example <code data-fixed="">utf-8</code>. On export, code is converted from the code page into it; on import it is converted back.</dd></div>
<div><dt>--detect-encoding <small>-d</small></dt><dd>Works the encoding out for each file: a byte order mark decides, text that is valid UTF-8 is read as UTF-8, anything else as the code page. On export, a file that already exists keeps its encoding and a new file is written in the code page. Cannot be combined with <code data-fixed="">--encoding</code> or <code data-fixed="">--bidirectional</code>.</dd></div>
</dl>
~~~

~~~{raw} html
<p>For most projects the default is the right choice, together with an <a href="editor-setup.html">editor set to the same code page</a>. Whichever encoding you use, use it for every command on that folder.</p>
~~~

One limit remains whatever the files use: a character the code page cannot represent, such as Japanese text on a Western system, cannot be stored in the VBA editor. When a class module or UserForm containing one has to be imported as a whole, vba-edit stops and names the character instead of importing it damaged.
