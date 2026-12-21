# Work on an Access database

~~~{raw} html
<p class="who">Your application lives in an .accdb</p>
~~~

<!-- setup -->

Access projects are mostly code behind forms and reports, plus a set of standard and class modules. All of that exports to files.

~~~{raw} html
<pre class="cmd" data-fixed=""><span class="p">PS&gt; </span>access-vba edit -f Orders.accdb --vba-directory src</pre>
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
<li>Saving <code data-fixed="">Form_OrderEntry.cls</code> updates the form's code in place <span class="badge new">0.6</span>. The form's layout stays in Access, where you design it.</li>
<li>A new form needs to exist in Access, with <em>Has Module</em> set, before its code file can be imported.</li>
<li>Keep the database in a trusted location, and close it yourself after the session.</li>
</ul>
~~~
