# Edit VBA in your own editor

Keep your Office macros in plain text files. Save a change in your editor, see it in Office, and review the diff in Git.

<div class="vba-actions"><a href="quickstart.html">Start in five minutes <span aria-hidden="true">→</span></a><a href="overview.html">Explore the guide</a></div>

## Try a command

<!-- setup -->

<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src</pre>

Run this in the folder containing a **copy** of your <span data-app-noun>workbook</span>. The [edit command](edit.md) exports the modules to `src` and watches for saves. Press **Ctrl+C** to stop.

## An Excel session

~~~{raw} html
<div class="term" data-cast="edit">
<div class="term-bar"><span aria-hidden="true" class="term-dots"><i></i><i></i><i></i></span><span class="term-title">excel-vba edit: a real session, recorded</span></div>
<pre aria-label="Terminal recording of an edit session" class="term-body" tabindex="0">PS C:\Projects\budget&gt; excel-vba edit -f Budget.xlsm --vba-directory src
(the recording needs JavaScript; the commands are shown as text)</pre>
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
Module filter <filter>
Encoding <encoding>
Safety prompts <safety>
Logs and colours <output>
~~~

~~~{toctree}
:hidden:
:maxdepth: 1
:caption: Two-way sync

Bidirectional editing <bidirectional>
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
Vendor code <uc-vendor>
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
Upgrading to 0.6.1 <versions>
Getting help <help>
~~~
