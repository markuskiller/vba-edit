# Edit VBA in your own editor

Keep your Office macros in plain text files. Save a change in your editor, see it in Office, and review the diff in Git.

<div class="vba-actions"><a href="quickstart.html">Start in five minutes <span aria-hidden="true">→</span></a><a href="overview.html">Explore the guide</a></div>

## Try a command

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

<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src</pre>

Run this in the folder containing a **copy** of your <span data-app-noun>workbook</span>. The [edit command](edit.md) exports the modules to `src` and watches for saves. Press **Ctrl+C** to stop.

## An Excel session

~~~{raw} html
<div class="term">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">excel-vba edit: what a session looks like</span></div>
<pre class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src
NOTE: Deleting a VBA module file will also delete it in the VBA editor!
Exported: ThisWorkbook
Exported: Sheet1
Exported: Reporting
Exported: Helpers
Exported: Invoice
Watching for changes in C:\Projects\budget\src...
Processing changes in Reporting.bas
Successfully processed: Reporting.bas</pre>
</div>
~~~

## Keep working

- [Put your code under version control](uc-git.md) and review changes before you commit.
- [Set up your editor](editor-setup.md) to read exported files correctly.
- [Create a configuration file](config.md) for options you use on every run.

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Get going

Quickstart <quickstart>
Overview <overview>
Install <install>
Allow VBA access <trust>
Editor setup <editor-setup>
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Concepts

What ends up on disk <files>
Which document is used <document>
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Commands

edit <edit>
export <export>
import <import>
check <check>
config-gen <config-gen>
references <references>
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Options in depth

Headers and UserForms <headers>
Rubberduck folders <folders>
Encoding <encoding>
Safety prompts <safety>
Logs and colours <output>
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Configuration

Config files <config>
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Per application

Excel, Word, PowerPoint, Access <apps>
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Use cases

Version control <uc-git>
AI assistants <uc-ai>
Team setup <uc-team>
Offline refactoring <uc-refactor>
Access databases <uc-access>
Scripts and automation <uc-auto>
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Reference

Troubleshooting <troubleshooting>
Known limitations <limits>
Known problems in 0.5.1 <known-problems>
Versions <versions>
Getting help <help>
~~~
