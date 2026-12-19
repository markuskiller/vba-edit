# Encoding

~~~{raw} html
<p>The VBA editor is not Unicode-aware: it reads and writes code in the Windows code page of the system, which is <code data-fixed="">cp1252</code> on Western European and US systems. vba-edit writes your files in that same code page by default. Keep it that way in this version, and set your <a href="editor-setup.html">editor to the same code page</a>.</p>
~~~

~~~{raw} html
<dl class="opts">
<div><dt>--encoding ENC <small>-e</small></dt><dd>Names the encoding vba-edit reads and writes with. It does not convert: the code that Office hands over is in the code page, and it is read in the encoding you name. With <code data-fixed="">utf-8</code>, a module containing an umlaut or accent fails to export or comes out garbled. Only useful to name the code page of your system explicitly.</dd></div>
<div><dt>--detect-encoding <small>-d</small></dt><dd>Does not detect anything in this version; every file is read in the system's default encoding. Cannot be combined with <code data-fixed="">--encoding</code>.</dd></div>
</dl>
~~~

~~~{raw} html
<p>If you want UTF-8 in your repository, let Git do the conversion with <code data-fixed="">working-tree-encoding</code>, as shown under <a href="uc-git.html">version control</a>.</p>
~~~
