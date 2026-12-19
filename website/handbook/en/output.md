# Logs and colours

~~~{raw} html
<dl class="opts">
<div><dt>--verbose <small>-v</small></dt><dd>Prints more detail: the options in effect, resolved paths, per-module decisions, and full error traces.</dd></div>
<div><dt>--logfile [FILE] <small>-l</small></dt><dd>Also writes a detailed log to a file. Without a name it is <code data-fixed="">vba_edit.log</code> in the current directory. The name may contain <a href="config.html#placeholders">placeholders</a>.</dd></div>
<div><dt>--no-color <small>--no-colour</small></dt><dd>Switches coloured output off.</dd></div>
</dl>
~~~

~~~{raw} html
<p>In a terminal, success is shown in green, warnings in yellow, errors in red, and paths and technical terms are highlighted. Colours are left out automatically when the output is redirected or piped, and when the <code data-fixed="">NO_COLOR</code> environment variable is set.</p>
~~~
