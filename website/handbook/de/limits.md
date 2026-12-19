# Bekannte Einschränkungen

~~~{raw} html
<ul><li><strong>Nur Windows und Desktop-Office.</strong> vba-edit steuert Office über die Automatisierungsschnittstelle von Windows. Office für Mac und Office im Web werden nicht unterstützt.</li><li>Das Layout von Formularen gestaltest du in Office. Die <code data-fixed="">.frx</code>-Datei einer UserForm wird mitgeführt, lässt sich jedoch nicht als Text bearbeiten. Bei Access-Formularen und -Berichten wird nur ihr Code exportiert.</li><li><code>edit</code> erkennt keine Änderungen im VBA-Editor. Verwende <code>export</code>, um diese in die Dateien zu übernehmen.</li><li>Vorlagen und Add-Ins (<code data-fixed="">.xltm</code>, <code data-fixed="">.xlam</code>, <code data-fixed="">.dotm</code>, <code data-fixed="">.potm</code>) funktionieren wahrscheinlich, wurden aber kaum getestet.</li><li>Passwortgeschützte VBA-Projekte musst du zuerst im VBA-Editor entsperren.</li></ul>
~~~
