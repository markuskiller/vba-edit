# Zeichenkodierung

~~~{raw} html
<p>Der VBA-Editor unterstützt kein Unicode. Er liest und schreibt Code mit der Windows-Codepage des Systems, auf westeuropäischen und US-amerikanischen Systemen also cp1252. Standardmässig speichert vba-edit die Dateien in derselben Codepage. Behalte diese Einstellung in 0.5.1 bei und <a href="editor-setup.html">richte deinen Editor entsprechend ein</a>.</p>
~~~

~~~{raw} html
<dl class="opts"><div><dt>--encoding ENC <small>-e</small></dt><dd>Legt die Kodierung fest, mit der vba-edit liest und schreibt. In dieser Version findet keine Konvertierung statt: Der von Office in der Codepage gelieferte Code wird in der angegebenen Kodierung gelesen. Bei <code data-fixed="">utf-8</code> können Umlaute und Akzente zu fehlgeschlagenen Exporten oder fehlerhafter Darstellung führen. Verwende die Option nur, um die tatsächliche Codepage deines Systems anzugeben.</dd></div><div><dt>--detect-encoding <small>-d</small></dt><dd>Erkennt in dieser Version keine Kodierung. Jede Datei wird mit der Standardkodierung des Systems gelesen. Nicht mit <code data-fixed="">--encoding</code> kombinierbar.</dd></div></dl>
~~~

~~~{raw} html
<p>Wenn du UTF-8 im Repository möchtest, lass Git mit <code data-fixed="">working-tree-encoding</code> die Konvertierung übernehmen; siehe <a href="uc-git.html">Versionsverwaltung</a>.</p>
~~~
