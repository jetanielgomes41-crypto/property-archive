# Property Archive versions

Each version says how to get it:
- Update file: computers that already have the program can drop the UPDATE file onto the window.
- Full install: the FULL download is needed (new outside component or a change to the launcher).

## V1.0.2
Install: full download (the part that starts the program changed)
- The downloaded folder is never written to on Windows: settings, fonts, updates and the log always go to the installed program folder, even before installing. The same downloaded folder or zip can install any number of computers
- Installing no longer copies settings out of the downloaded folder
- A downloaded folder used by V1.0.0 or V1.0.1 is cleaned on the first start: its settings move to the installed folder

## V1.0.1
Install: full download (V1.0.0 does not open on Windows, so its update cannot be dropped onto the window)
- Fixed: the program did not open on Windows ("No package metadata was found for werkzeug"). A new version of the web component, released after V1.0.0 was tested, needs its package information inside the program; the build now includes it, and the program works without it too

## V1.0.0
Install: full download (first version)
- Built on the Invoice Archive V2.9.1 engine: inbox, reading, filing, locking, history, backup, updates, Windows install
- Properties: your own reference, address, parish, business (sale or rent), status, typology, owner, matrix article, land registry number, price, note
- Property documents: 24 kinds in five folders (property, owner, mediation, deal, other), one folder per property, named {type}_{ref}_{date}
- Reading of property documents: kind of document, issue date, valid-until date, matrix article, registry number and certificate number from the text; the property is found by article, registry number, reference or address
- Valid-until proposed from the kind of document (certidão permanente 6 months, caderneta 12 months, certificado energético 10 years), always editable
- Checklist per property (sale and rent lists in Settings), with OK, missing, expires soon, expired, not applicable, later (CPCV from reserved, deed and lease from sold / rented)
- Warnings for documents that expired or expire within 30 days (open properties only), with a counter on the Properties tab
- New property from the inbox, with what was read filled in; other inbox documents with the same article get it too
- One property for all ticked files at once
- Invoices can be linked to a property; the property shows them with totals
- Dossier zip per property: documents in their folders, invoices, checklist in Excel
- Changing a property's reference or address moves and renames its documents (a file open elsewhere moves on the next save)
- Archive tab: filter by documents or invoices, by property and by kind of document; valid-until column
- The accountant's export holds invoices only
- English, Portuguese, Spanish and French
