# Edit VBA in your own editor

Keep your Office macros in plain text files. Save a change in your editor, see it in Office, and review the diff in Git.

<div class="vba-actions"><a href="quickstart.html">Start in five minutes <span aria-hidden="true">→</span></a><a href="overview.html">Explore the guide</a></div>

## Try a command

<!-- setup -->

<pre class="cmd"><span class="p">PS&gt; </span>excel-vba edit -f Budget.xlsm --vba-directory src</pre>

Run this in the folder containing a **copy** of your <span data-app-noun>workbook</span>. The [edit command](edit.md) exports the modules to `src` and watches for saves. Press **Ctrl+C** to stop.

## An Excel session

<!-- terminal -->

## Keep working

- [Put your code under version control](uc-git.md) and review changes before you commit.
- [Set up your editor](editor-setup.md) to read exported files correctly.
- [Create a configuration file](config.md) for options you use on every run.

<!-- contents -->
