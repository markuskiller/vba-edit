# Work on an Access database

~~~{raw} html
<p class="who">Your application lives in an .accdb</p>
~~~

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

Access projects are mostly code behind forms and reports, plus a set of standard and class modules. All of that exports to files, which is enough to put a database's code under version control and to search and review it.

~~~{raw} html
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>access-vba export -f Orders.accdb --vba-directory src --in-file-headers</pre>
~~~

~~~{raw} html
<div class="tree"><span class="d">src\</span>
├── Form_Customers.cls     <span class="n">code behind the form "Customers"</span>
├── Form_OrderEntry.cls    <span class="n">code behind the form "OrderEntry"</span>
├── Report_Invoice.cls     <span class="n">code behind the report "Invoice"</span>
├── modPricing.bas
└── clsOrder.cls</div>
~~~

~~~{raw} html
<ul>
<li>Standard and class modules (<code data-fixed="">modPricing.bas</code>, <code data-fixed="">clsOrder.cls</code>) can be edited live with <code data-fixed="">access-vba edit</code>, or imported.</li>
<li>Do not import or save the <code data-fixed="">Form_…</code> and <code data-fixed="">Report_…</code> files: in this version they are <a href="apps.html#apps-access">export-only</a>, and bringing one back adds a stray class module instead of updating the form. Change that code in Access and export again.</li>
<li>Keep the database in a trusted location. <code data-fixed="">export</code> closes Access when it is done.</li>
</ul>
~~~
