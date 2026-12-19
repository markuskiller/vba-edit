# Getting help

~~~{raw} html
<div aria-label="Your setup" class="setup" role="group">
<span class="setup-label">Your setup</span>
<span aria-label="Office application" class="seg" role="group">
<button data-tool="excel" type="button"><i class="dot"></i>Excel</button>
<button data-tool="word" type="button"><i class="dot"></i>Word</button>
<button data-tool="powerpoint" type="button"><i class="dot"></i>PowerPoint</button>
<button data-tool="access" type="button"><i class="dot"></i>Access</button>
</span>
<span aria-label="How you run the tool" class="seg" role="group">
<button data-run="uvx" type="button">uvx</button><button data-run="installed" type="button">installed</button>

<button data-run="exe" type="button">.exe</button>
</span>
<span class="setup-hint">Commands follow your choice. Terminal samples show Excel.</span>
</div>
~~~

~~~{raw} html
<ul>
<li><strong>Built-in help.</strong> <code>excel-vba --help</code> and <code>excel-vba &lt;command&gt; --help</code> list every option of the version you have installed.</li>
<li><strong>Questions, bugs, ideas.</strong> Open an <a href="https://github.com/markuskiller/vba-edit/issues">issue on GitHub</a>. A log from <code data-fixed="">--verbose --logfile</code> makes a report far easier to act on.</li>
<li><strong>Source and releases.</strong> <a href="https://github.com/markuskiller/vba-edit">github.com/markuskiller/vba-edit</a>, <a href="https://pypi.org/project/vba-edit/">PyPI</a>.</li>
</ul>
~~~

vba-edit is released under the BSD 3-Clause licence. It builds on an idea first implemented for Excel in xlwings, with many contributions from @onderhold since 0.4.0.
